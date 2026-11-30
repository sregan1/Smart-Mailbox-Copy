using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;

namespace SmartMailboxCopy;

/// <summary>Guarded Microsoft Graph HTTP: every authenticated request must pass the session's guard; throttling is retried.</summary>
public sealed class GraphHttp
{
    public const string Graph = "https://graph.microsoft.com/v1.0";

    private readonly HttpClient _http = new() { Timeout = TimeSpan.FromMinutes(10) };
    private readonly RunLog _log;
    private int _throttles;

    public GraphHttp(RunLog log) => _log = log;

    public int Throttles => _throttles;

    /// <summary>
    /// Stops every request and every wait between retries when cancelled, so Stop works in any phase (including verification).
    /// Set once by whoever owns the run, before the first request.
    /// </summary>
    public CancellationToken Cancel { get; set; }

    private const int MaxAttempts = 7;

    // ---- adaptive throttling ----
    // One controller for every request this instance sends (both mailboxes, imports and verification together). A throttle response pauses ALL
    // requests until the server's Retry-After has passed, and halves the number allowed in flight (once per burst). After a run of clean responses
    // the limit climbs back one step at a time, up to MaxConcurrency (about 4 per mailbox is the measured sweet spot).
    private const int MaxConcurrency = 4, RampAfterSuccesses = 30;
    private static readonly TimeSpan CutCooldown = TimeSpan.FromSeconds(5), RampCooldown = TimeSpan.FromSeconds(10);
    private readonly object _tl = new();
    private int _limit = MaxConcurrency, _active, _successes;
    private DateTime _pausedUntil = DateTime.MinValue, _lastCut = DateTime.MinValue;

    /// <summary>How many requests may be in flight right now (between 1 and 4); it drops when the server throttles and recovers when it stops.</summary>
    public int CurrentLimit { get { lock (_tl) return _limit; } }

    private async Task EnterAsync(CancellationToken ct)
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

    private void Exit() { lock (_tl) _active--; }

    private void OnThrottled(TimeSpan wait, string side)
    {
        int? cutTo = null;
        lock (_tl)
        {
            var now = DateTime.UtcNow;
            if (now + wait > _pausedUntil) _pausedUntil = now + wait;
            _successes = 0;
            if (now - _lastCut > CutCooldown && _limit > 1) { _limit = Math.Max(1, _limit / 2); _lastCut = now; cutTo = _limit; }
        }
        if (cutTo != null) _log.Warn($"[{side}] throttled: all requests pause for {wait.TotalSeconds:0}s and the copy slows to {cutTo} at a time; it speeds up again when the server stops throttling.");
    }

    private void OnClean()
    {
        int? rampTo = null;
        lock (_tl)
        {
            if (_limit >= MaxConcurrency) { _successes = 0; return; }
            if (++_successes >= RampAfterSuccesses && DateTime.UtcNow - _lastCut > RampCooldown) { _limit++; _successes = 0; rampTo = _limit; }
        }
        if (rampTo != null) _log.Info($"No throttling for a while: speeding up to {rampTo} at a time.");
    }

    /// <param name="session">The session whose token and guard apply; null for the pre-authenticated import URL.</param>
    public async Task<(int Status, string Body)> SendAsync(TenantSession? session, HttpMethod method, string url, HttpContent? content = null)
    {
        if (session != null && !(session.Allowed?.Invoke(method, url) ?? false))
            throw new InvalidOperationException($"Refusing [{session.Role}] {method} {url}");

        var ct = Cancel;
        for (var attempt = 0; ; attempt++)
        {
            ct.ThrowIfCancellationRequested();
            using var req = new HttpRequestMessage(method, url) { Content = content == null ? null : await CloneAsync(content) };
            if (session != null) req.Headers.Authorization = new AuthenticationHeaderValue("Bearer", await session.GetTokenAsync());
            var side = session?.Role.ToString() ?? "Import";
            var path = RunLog.RedactUrl(session == null ? new Uri(url).GetLeftPart(UriPartial.Path) : url.Replace(Graph, ""));
            var clock = System.Diagnostics.Stopwatch.StartNew();
            HttpResponseMessage resp; string text;
            await EnterAsync(ct);   // waits while a throttle pause is on or the allowed number of requests is already in flight
            var held = true;
            void Release() { if (held) { held = false; Exit(); } }   // never held across a retry wait, so a waiting request does not block others
            try
            {
                resp = await _http.SendAsync(req, ct);
                text = await resp.Content.ReadAsStringAsync(ct);
                Release();
            }
            catch (OperationCanceledException) when (ct.IsCancellationRequested) { Release(); throw; }
            catch (Exception ex) when (ex is HttpRequestException or TaskCanceledException or IOException && attempt < MaxAttempts - 1)
            {
                Release();
                // a dropped connection, a DNS hiccup or a timeout: wait and try again instead of failing the whole mailbox
                Interlocked.Increment(ref _throttles);
                var wait = TimeSpan.FromSeconds(Math.Min(60, 5 * (attempt + 1)));
                _log.Warn($"[{side}] {method} {path} failed before any response ({ex.GetType().Name}: {ex.Message}) — waiting {wait.TotalSeconds:0}s, then retrying (attempt {attempt + 1} of {MaxAttempts})");
                await Task.Delay(wait, ct);
                continue;
            }
            catch (Exception ex) { Release(); _log.Error($"[{side}] {method} {path} failed before any response (attempt {attempt + 1}): {ex.GetType().Name}: {ex.Message}", ex); throw; }
            finally { Release(); }
            using var _ = resp;
            var code = (int)resp.StatusCode;
            _log.Debug($"[{side}] {method} {path} -> {code} in {clock.ElapsedMilliseconds} ms, {text.Length} bytes{(attempt > 0 ? $" (attempt {attempt + 1})" : "")}");
            if (code is 429 or 500 or 502 or 503 or 504 && attempt < MaxAttempts - 1)
            {
                Interlocked.Increment(ref _throttles);
                var wait = RetryDelay(resp, attempt);
                if (code is 429 or 503) OnThrottled(wait, side);   // tell every other request too, and slow down
                _log.Warn($"[{side}] {code} on {method} {path} — waiting {wait.TotalSeconds:0}s, then retrying (attempt {attempt + 1} of {MaxAttempts})");
                await Task.Delay(wait, ct);
                continue;
            }
            if (code is 429 or 503) OnThrottled(RetryDelay(resp, attempt), side);   // out of retries: still slow everything down
            else OnClean();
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

    public async Task<(int Status, JsonElement Json, string Body)> JsonAsync(TenantSession session, HttpMethod method, string url, object? body = null)
    {
        var content = body == null ? null : new StringContent(JsonSerializer.Serialize(body), Encoding.UTF8, "application/json");
        var (status, text) = await SendAsync(session, method, url, content);
        JsonElement el = default;
        try { if (text.Length > 0) el = JsonDocument.Parse(text).RootElement.Clone(); } catch { }
        return (status, el, text);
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

    private static async Task<HttpContent> CloneAsync(HttpContent c)
    {
        var copy = new ByteArrayContent(await c.ReadAsByteArrayAsync());
        foreach (var h in c.Headers) copy.Headers.TryAddWithoutValidation(h.Key, h.Value);
        return copy;
    }
}
