using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;

namespace SmartMailboxCopy;

/// <summary>Guarded Microsoft Graph HTTP: every authenticated request must pass the session's guard; throttling is retried.</summary>
public sealed class GraphHttp
{
    public const string Graph = "https://graph.microsoft.com/v1.0";

    private readonly HttpClient _http;
    private readonly RunLog _log;
    private int _throttles, _networkRetries;

    public GraphHttp(RunLog log) : this(log, null) { }

    /// <summary>A handler is only passed by the offline tests.</summary>
    internal GraphHttp(RunLog log, HttpMessageHandler? handler)
    {
        _log = log;
        _http = handler == null ? new HttpClient() : new HttpClient(handler, disposeHandler: false);
        _http.Timeout = TimeSpan.FromMinutes(10);
    }

    public int Throttles => _throttles;
    /// <summary>Requests repeated after a dropped connection, timeout or 5xx (not throttling).</summary>
    public int NetworkRetries => _networkRetries;

    /// <summary>
    /// Stops every request and every wait between retries when cancelled, so Stop works in any phase (including verification).
    /// Set once by whoever owns the run, before the first request.
    /// </summary>
    public CancellationToken Cancel { get; set; }

    private const int MaxAttempts = 7;
    /// <summary>How long a lost connection is waited for before the request (and so the mailbox) fails.</summary>
    public TimeSpan OutageLimit { get; set; } = TimeSpan.FromMinutes(30);

    /// <summary>The request never reached the server (no network, no DNS, no connection), so it is safe to send again, even a create or an import.</summary>
    internal static bool NeverSent(Exception ex) =>
        ex is HttpRequestException { HttpRequestError: HttpRequestError.NameResolutionError or HttpRequestError.ConnectionError or HttpRequestError.SecureConnectionError }
        || (ex is Microsoft.Identity.Client.MsalException && ex.InnerException is HttpRequestException);

    // ---- adaptive throttling ----
    // One controller PER MAILBOX (keyed by the account's address), because Microsoft throttles each mailbox on its own: the source and the target
    // each get their own budget of up to MaxConcurrency requests in flight instead of sharing one. A throttle response pauses only that mailbox's
    // requests until the server's Retry-After has passed, and halves its allowed number (once per burst). After a run of clean responses the limit
    // climbs back one step at a time, up to MaxConcurrency (about 4 per mailbox is the measured sweet spot). Imports count against the target's budget.
    private const int MaxConcurrency = 4, RampAfterSuccesses = 30;
    private static readonly TimeSpan CutCooldown = TimeSpan.FromSeconds(5), RampCooldown = TimeSpan.FromSeconds(10);

    private sealed class Limiter
    {
        private readonly RunLog _log;
        private readonly object _tl = new();
        private int _limit = MaxConcurrency, _active, _successes;
        private DateTime _pausedUntil = DateTime.MinValue, _lastCut = DateTime.MinValue;
        public Limiter(RunLog log) => _log = log;

        public int Limit { get { lock (_tl) return _limit; } }

        public async Task EnterAsync(CancellationToken ct)
        {
            while (true)
            {
                TimeSpan wait;
                lock (_tl)
                {
                    var now = DateTime.UtcNow;
                    if (_pausedUntil > now) wait = _pausedUntil - now;
                    else if (_active < _limit) { _active++; return; }
                    else wait = TimeSpan.FromMilliseconds(50);
                }
                await Task.Delay(wait, ct);
            }
        }

        public void Exit() { lock (_tl) _active--; }

        public void OnThrottled(TimeSpan wait, string side)
        {
            int? cutTo = null;
            lock (_tl)
            {
                var now = DateTime.UtcNow;
                if (now + wait > _pausedUntil) _pausedUntil = now + wait;
                _successes = 0;
                if (now - _lastCut > CutCooldown && _limit > 1) { _limit = Math.Max(1, _limit / 2); _lastCut = now; cutTo = _limit; }
            }
            if (cutTo != null) _log.Warn($"[{side}] throttled: this mailbox's requests pause for {wait.TotalSeconds:0}s and the copy slows to {cutTo} at a time; it speeds up again when the server stops throttling.");
        }

        public void OnClean(string side)
        {
            int? rampTo = null;
            lock (_tl)
            {
                if (_limit >= MaxConcurrency) { _successes = 0; return; }
                if (++_successes >= RampAfterSuccesses && DateTime.UtcNow - _lastCut > RampCooldown) { _limit++; _successes = 0; rampTo = _limit; }
            }
            if (rampTo != null) _log.Info($"[{side}] No throttling for a while: speeding up to {rampTo} at a time.");
        }
    }

    private readonly Dictionary<string, Limiter> _limiters = new(StringComparer.OrdinalIgnoreCase);
    private Limiter LimiterFor(string account)
    {
        lock (_limiters)
        {
            if (!_limiters.TryGetValue(account, out var l)) _limiters[account] = l = new Limiter(_log);
            return l;
        }
    }

    /// <summary>The lowest number of requests currently allowed in flight for any mailbox (between 1 and 4); it drops when the server throttles and recovers when it stops.</summary>
    public int CurrentLimit { get { lock (_limiters) return _limiters.Count == 0 ? MaxConcurrency : _limiters.Values.Min(l => l.Limit); } }

    /// <param name="session">The session whose token and guard apply; null for the pre-authenticated import URL.</param>
    /// <param name="idempotent">False for a request that must not be repeated when the first attempt may have been applied (an import): it is then retried
    /// only on 429/503, where the server did not process it, and never after a dropped connection, a timeout or another 5xx.</param>
    /// <param name="limitAs">For a request without a session (an import), the session whose mailbox budget it counts against.</param>
    public async Task<(int Status, string Body)> SendAsync(TenantSession? session, HttpMethod method, string url, HttpContent? content = null, bool idempotent = true, TenantSession? limitAs = null)
    {
        if (session != null && !(session.Allowed?.Invoke(method, url) ?? false))
            throw new RefusalException($"Refusing [{session.Role}] {method} {url}");
        return await SendCoreAsync(session, method, url, content, idempotent, limitAs);
    }

    /// <summary>The request loop (limiter, retries, logging) without the guard check: callers have already checked every request they send.</summary>
    private async Task<(int Status, string Body)> SendCoreAsync(TenantSession? session, HttpMethod method, string url, HttpContent? content, bool idempotent, TenantSession? limitAs)
    {
        var ct = Cancel;
        var gate = LimiterFor((session ?? limitAs)?.Upn ?? "");
        // The body is read once; every attempt wraps the same bytes (no copy per attempt, which matters for a 25 MB import).
        byte[]? payload = null; List<KeyValuePair<string, IEnumerable<string>>>? payloadHeaders = null;
        if (content != null) { payload = await content.ReadAsByteArrayAsync(ct); payloadHeaders = content.Headers.ToList(); content.Dispose(); }
        var side = session?.Role.ToString() ?? "Import";
        var path = RunLog.RedactUrl(session == null ? new Uri(url).GetLeftPart(UriPartial.Path) : url.Replace(Graph, ""));

        DateTime? offlineSince = null; var refreshed = false;
        for (var attempt = 0; ; attempt++)
        {
            ct.ThrowIfCancellationRequested();
            using var req = new HttpRequestMessage(method, url);
            if (payload != null)
            {
                var body = new ByteArrayContent(payload);
                foreach (var h in payloadHeaders!) body.Headers.TryAddWithoutValidation(h.Key, h.Value);
                req.Content = body;
            }
            var clock = System.Diagnostics.Stopwatch.StartNew();
            HttpResponseMessage resp; string text;
            await gate.EnterAsync(ct);   // waits while a throttle pause is on or the allowed number of requests is already in flight
            var held = true;
            void Release() { if (held) { held = false; gate.Exit(); } }   // never held across a retry wait, so a waiting request does not block others
            try
            {
                if (session != null) req.Headers.Authorization = new AuthenticationHeaderValue("Bearer", await session.GetTokenAsync());   // a lost connection can show up here first
                resp = await _http.SendAsync(req, ct);
                text = await resp.Content.ReadAsStringAsync(ct);
                Release();
            }
            catch (OperationCanceledException) when (ct.IsCancellationRequested) { Release(); throw; }
            catch (Exception ex) when (NeverSent(ex) && DateTime.UtcNow - (offlineSince ??= DateTime.UtcNow) < OutageLimit)
            {
                Release();
                Interlocked.Increment(ref _networkRetries);
                var wait = TimeSpan.FromSeconds(Math.Min(60, 5 * (attempt + 1)));
                _log.Warn($"[{side}] no connection ({ex.GetType().Name}: {ex.Message}) — waiting {wait.TotalSeconds:0}s, then trying again (for up to {OutageLimit.TotalMinutes:0} minutes)");
                await Task.Delay(wait, ct);
                continue;
            }
            catch (Exception ex) when (idempotent && !NeverSent(ex) && (ex is HttpRequestException or TaskCanceledException or IOException) && attempt < MaxAttempts - 1)
            {
                Release();
                // a dropped connection, a DNS hiccup or a timeout: wait and try again instead of failing the whole mailbox
                Interlocked.Increment(ref _networkRetries);
                var wait = TimeSpan.FromSeconds(Math.Min(60, 5 * (attempt + 1)));
                _log.Warn($"[{side}] {method} {path} failed before any response ({ex.GetType().Name}: {ex.Message}) — waiting {wait.TotalSeconds:0}s, then retrying (attempt {attempt + 1} of {MaxAttempts})");
                await Task.Delay(wait, ct);
                continue;
            }
            catch (Exception ex) { Release(); _log.Error($"[{side}] {method} {path} failed before any response (attempt {attempt + 1}): {ex.GetType().Name}: {ex.Message}", ex); throw; }
            finally { Release(); }
            using var _ = resp;
            var code = (int)resp.StatusCode;
            offlineSince = null;
            if (code == 401 && session != null && !refreshed)   // the token was refused mid-run: get a new one and try once more
            {
                refreshed = true;
                session.RefreshToken();
                _log.Warn($"[{side}] 401 on {method} {path} — getting a new token and trying once more");
                continue;
            }
            _log.Debug($"[{side}] {method} {path} -> {code} in {clock.ElapsedMilliseconds} ms, {text.Length} bytes{(attempt > 0 ? $" (attempt {attempt + 1})" : "")}");
            if ((code is 429 or 503 || (idempotent && code is 500 or 502 or 504)) && attempt < MaxAttempts - 1)
            {
                Interlocked.Increment(ref (code is 429 or 503 ? ref _throttles : ref _networkRetries));
                var wait = RetryDelay(resp, attempt);
                if (code is 429 or 503) gate.OnThrottled(wait, side);   // tell every other request to this mailbox too, and slow down
                _log.Warn($"[{side}] {code} on {method} {path} — waiting {wait.TotalSeconds:0}s, then retrying (attempt {attempt + 1} of {MaxAttempts})");
                await Task.Delay(wait, ct);
                continue;
            }
            if (code is 429 or 503) gate.OnThrottled(RetryDelay(resp, attempt), side);   // out of retries: still slow everything down
            else gate.OnClean(side);
            if (code >= 400) _log.Warn($"[{side}] {method} {path} -> HTTP {code}: {Truncate(text, 300)}");
            return (code, text);
        }
    }

    /// <summary>Retry-After may be a number of seconds or a date; either way the wait is capped so a bad header cannot stall a run.</summary>
    private static TimeSpan RetryDelay(HttpResponseMessage resp, int attempt)
    {
        var ra = resp.Headers.RetryAfter;
        TimeSpan? asked = ra?.Delta ?? (ra?.Date is { } d ? d - DateTimeOffset.UtcNow : null);
        var wait = asked ?? TimeSpan.FromSeconds(5 * (attempt + 1));
        if (wait < TimeSpan.FromSeconds(1)) wait = TimeSpan.FromSeconds(1);
        return wait > TimeSpan.FromMinutes(5) ? TimeSpan.FromMinutes(5) : wait;
    }

    /// <param name="idempotent">False for a create that must not be sent twice (see <see cref="SendAsync"/>).</param>
    public async Task<(int Status, JsonElement Json, string Body)> JsonAsync(TenantSession session, HttpMethod method, string url, object? body = null, bool idempotent = true)
    {
        var content = body == null ? null : new StringContent(JsonSerializer.Serialize(body), Encoding.UTF8, "application/json");
        var (status, text) = await SendAsync(session, method, url, content, idempotent);
        JsonElement el = default;
        try { if (text.Length > 0) { using var doc = JsonDocument.Parse(text); el = doc.RootElement.Clone(); } } catch { }
        return (status, el, text);
    }

    /// <summary>The most GETs Graph accepts in one $batch call.</summary>
    public const int MaxBatch = 20;

    /// <summary>
    /// Reads up to 20 URLs in one Graph $batch call and returns each one's status and JSON body, in the order given. Read-only by construction: the
    /// method is fixed to GET here, and every sub-request is checked against the session's guard exactly as if it were sent alone (so the source
    /// still cannot read anything outside what the tree walk listed). Sub-requests that were throttled (429/503/504) are sent again after the wait the
    /// server asks for. Throws if the $batch call itself fails; the caller may then fall back to single requests.
    /// </summary>
    /// <param name="relativeUrls">URLs relative to the Graph root, for example "/users/x/messages/ID?$select=id".</param>
    public async Task<List<(int Status, JsonElement Json)>> BatchGetAsync(TenantSession session, IReadOnlyList<string> relativeUrls)
    {
        var n = relativeUrls.Count;
        if (n == 0) return new();
        if (n > MaxBatch) throw new ArgumentException($"A $batch call holds at most {MaxBatch} requests.");
        foreach (var u in relativeUrls)
            if (!(session.Allowed?.Invoke(HttpMethod.Get, Graph + u) ?? false)) throw new RefusalException($"Refusing [{session.Role}] GET {u}");

        var results = new (int Status, JsonElement Json)[n];
        var pending = Enumerable.Range(0, n).ToList();
        const int MaxRounds = 5;
        for (var round = 0; pending.Count > 0; round++)
        {
            Cancel.ThrowIfCancellationRequested();
            var payload = JsonSerializer.Serialize(new { requests = pending.Select(i => new { id = i.ToString(), method = "GET", url = relativeUrls[i] }) });
            var (code, text) = await SendCoreAsync(session, HttpMethod.Post, Graph + "/$batch", new StringContent(payload, Encoding.UTF8, "application/json"), true, null);
            if (code != 200) throw new InvalidOperationException($"$batch failed ({code}): {Truncate(text, 200)}");
            using var doc = JsonDocument.Parse(text);
            var again = new List<int>(); var answered = new HashSet<int>(); var wait = TimeSpan.Zero; var throttled = false;
            foreach (var r in doc.RootElement.GetProperty("responses").EnumerateArray())
            {
                if (!int.TryParse(r.GetProperty("id").GetString(), out var i) || i < 0 || i >= n) continue;
                var st = r.GetProperty("status").GetInt32(); answered.Add(i);
                if (st is 429 or 503 or 504 && round < MaxRounds - 1)
                {
                    again.Add(i); throttled |= st != 504;
                    var ra = r.TryGetProperty("headers", out var hs) && hs.ValueKind == JsonValueKind.Object && hs.TryGetProperty("Retry-After", out var rv) && int.TryParse(rv.GetString(), out var secs) ? secs : 5 * (round + 1);
                    wait = TimeSpan.FromSeconds(Math.Clamp(Math.Max(wait.TotalSeconds, ra), 1, 300));
                    continue;
                }
                results[i] = (st, r.TryGetProperty("body", out var b) && b.ValueKind == JsonValueKind.Object ? b.Clone() : default);
            }
            foreach (var i in pending) if (!answered.Contains(i)) { if (round < MaxRounds - 1) again.Add(i); else results[i] = (0, default); }   // no answer at all
            if (again.Count > 0)
            {
                Interlocked.Increment(ref _throttles);
                if (throttled) LimiterFor(session.Upn).OnThrottled(wait == TimeSpan.Zero ? TimeSpan.FromSeconds(1) : wait, session.Role.ToString());
                _log.Warn($"[{session.Role}] {again.Count} of {pending.Count} reads in a $batch call were throttled or unanswered — waiting {Math.Max(1, wait.TotalSeconds):0}s, then asking again (round {round + 1} of {MaxRounds})");
                await Task.Delay(wait == TimeSpan.Zero ? TimeSpan.FromSeconds(1) : wait, Cancel);
            }
            pending = again;
        }
        return results.ToList();
    }

    /// <summary>GET with paging: follows @odata.nextLink and returns every element of "value".</summary>
    public async Task<List<JsonElement>> GetAllAsync(TenantSession session, string url)
    {
        var all = new List<JsonElement>();
        string? next = url;
        while (next != null)
        {
            var (status, json, body) = await JsonAsync(session, HttpMethod.Get, next);
            if (status != 200) throw new InvalidOperationException($"GET failed ({status}): {Truncate(body)}");
            foreach (var v in json.GetProperty("value").EnumerateArray()) all.Add(v);
            next = json.TryGetProperty("@odata.nextLink", out var nl) ? nl.GetString() : null;
        }
        return all;
    }

    public static string Truncate(string s, int n = 400) => s.Length <= n ? s.Replace("\n", " ") : s[..n].Replace("\n", " ") + "…";
}
