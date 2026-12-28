namespace SmartMailboxCopy;

public enum MailboxState { Waiting, Running, Done, Problems, Failed, Skipped }

/// <summary>Where one mailbox in a batch stands.</summary>
public sealed record MailboxProgress(int Index, MapRow Row, MailboxState State, TreeOutcome? Outcome, string Message);

public sealed record BatchOutcome(IReadOnlyList<MailboxProgress> Results)
{
    public int Done => Results.Count(r => r.State == MailboxState.Done);
    public int Problems => Results.Count(r => r.State is MailboxState.Problems);
    public int Failed => Results.Count(r => r.State == MailboxState.Failed);
}

/// <summary>
/// Copies many mailboxes, each exactly as a single copy-tree run (same guards, journal and verification). By default one after another; with a
/// parallelism above 1, that many at the same time (each mailbox has its own connection, request budget and journal, so they do not interfere).
/// A problem in one mailbox is recorded and the batch carries on with the next. Logs name mailboxes by number, never by address;
/// the addresses appear only in the results the caller receives.
/// Meant for application (app-only) access: one app can reach each mailbox without anyone signing in as that person.
/// </summary>
public sealed class BatchCopier
{
    /// <summary>The most mailboxes copied at once. Each one already runs several items at a time, and Microsoft also limits what one app may do in one tenant.</summary>
    public const int MaxParallelism = 4;

    private readonly CopyConfig _cfg; private readonly IReadOnlyList<MapRow> _rows; private readonly Func<TreeOptions> _options; private readonly RunLog _log;
    private readonly int _parallel;
    public BatchCopier(CopyConfig cfg, IReadOnlyList<MapRow> rows, Func<TreeOptions> options, RunLog log, int parallelism = 1)
    { _cfg = cfg; _rows = rows; _options = options; _log = log; _parallel = Math.Clamp(parallelism, 1, MaxParallelism); }

    public event Action<MailboxProgress>? MailboxChanged;
    // Per-mailbox detail, forwarded from the TreeCopier currently running (the index says which mailbox).
    public event Action<int, string>? PhaseChanged;
    /// <summary>(mailbox number, phase number 1 to 6)</summary>
    public event Action<int, int>? PhaseStepChanged;
    /// <summary>(mailbox number, messages compared so far, messages to compare)</summary>
    public event Action<int, int, int>? VerifyProgressChanged;
    private readonly System.Collections.Concurrent.ConcurrentDictionary<int, TreeCopier> _running = new();
    /// <summary>The lowest number of requests per mailbox allowed at once across the mailboxes running now (4 normally, fewer while Microsoft is throttling).</summary>
    public int CurrentLimit => _running.IsEmpty ? 4 : _running.Values.Min(c => c.CurrentLimit);
    public event Action<int, IReadOnlyList<FolderInfo>>? FoldersDiscovered;
    public event Action<int, FolderProgress>? FolderChanged;
    public event Action<int, TreeTotals>? TotalsChanged;
    private void Raise(Action a) { try { a(); } catch { } }

    public async Task<BatchOutcome> RunAsync(CancellationToken ct = default)
    {
        var problems = MailboxMap.Validate(_rows, _cfg.IsProtected);
        if (problems.Count > 0) throw new InvalidOperationException("The mailbox map has problems:\n  " + string.Join("\n  ", problems));

        var slots = new MailboxProgress?[_rows.Count];
        _log.Hide(_rows.SelectMany(r => new[] { r.Source, r.Target }).ToArray());
        if (_parallel > 1) _log.Info($"Copying {_parallel} mailboxes at the same time. Lines are tagged [#n] with the mailbox's number in the list.");

        var tryAgain = new System.Collections.Concurrent.ConcurrentDictionary<int, TreeOptions>();   // mailboxes that failed for a reason that may pass
        using var awake = new KeepAwake();

        async Task RunOne(int i, TreeOptions? again = null)
        {
            var row = _rows[i]; var n = i + 1;
            if (ct.IsCancellationRequested)
            {
                slots[i] = new MailboxProgress(n, row, MailboxState.Skipped, null, "Stopped before this mailbox started.");
                Raise(() => MailboxChanged?.Invoke(slots[i]!));
                return;
            }
            _log.Context = n.ToString();   // follows this mailbox's own work, so mailboxes running side by side do not mix
            _log.Info($"\n##### Mailbox {n} of {_rows.Count}");
            Raise(() => MailboxChanged?.Invoke(new MailboxProgress(n, row, MailboxState.Running, null, "Copying…")));
            var cfg = new CopyConfig(_cfg.Source with { Upn = row.Source }, _cfg.Target with { Upn = row.Target }, _cfg.Protected, _cfg.RememberSignInTenants);
            var options = again ?? _options();
            var copier = new TreeCopier(cfg, options, _log);
            copier.PhaseChanged += p => Raise(() => PhaseChanged?.Invoke(n, p));
            copier.FoldersDiscovered += f => Raise(() => FoldersDiscovered?.Invoke(n, f));
            copier.FolderChanged += f => Raise(() => FolderChanged?.Invoke(n, f));
            copier.TotalsChanged += t => Raise(() => TotalsChanged?.Invoke(n, t));
            copier.PhaseStep += k => Raise(() => PhaseStepChanged?.Invoke(n, k));
            copier.VerifyProgress += (d, t) => Raise(() => VerifyProgressChanged?.Invoke(n, d, t));
            _running[n] = copier;
            MailboxProgress done;
            try
            {
                done = Summarize(n, row, await copier.RunAsync(ct));
            }
            catch (OperationCanceledException) { done = new MailboxProgress(n, row, MailboxState.Skipped, null, "Stopped. Run again to resume; finished items are remembered."); }
            catch (Exception ex)
            {
                _log.Error($"Mailbox {n} stopped: {ex.GetType().Name}: {ex.Message}", ex);
                done = new MailboxProgress(n, row, MailboxState.Failed, null, ex.Message);
                if (again == null && IsTemporary(ex)) tryAgain[i] = copier.JournalOpened ? options.Resumed() : options;
            }
            _running.TryRemove(n, out _);
            slots[i] = done;
            Raise(() => MailboxChanged?.Invoke(done));
        }

        // Each worker takes the next mailbox in list order, so they start in the order shown and a stop leaves only the last ones unstarted.
        var next = -1;
        var workers = Enumerable.Range(0, Math.Min(_parallel, _rows.Count)).Select(_ => Task.Run(async () =>
        {
            while (true)
            {
                var i = Interlocked.Increment(ref next);
                if (i >= _rows.Count) return;
                await RunOne(i);
            }
        })).ToList();
        await Task.WhenAll(workers);

        foreach (var (i, options) in tryAgain.OrderBy(x => x.Key))
        {
            if (ct.IsCancellationRequested) break;
            _log.Context = "";
            _log.Info($"Mailbox {i + 1} failed for a reason that may have passed; trying it once more.");
            await RunOne(i, options);
        }

        var results = slots.Select((p, i) => p ?? new MailboxProgress(i + 1, _rows[i], MailboxState.Skipped, null, "Stopped before this mailbox started.")).ToList();
        _log.Context = "";
        _log.Info($"\nBatch finished: {results.Count(r => r.State == MailboxState.Done)} done, {results.Count(r => r.State == MailboxState.Problems)} with problems, {results.Count(r => r.State == MailboxState.Failed)} failed, {results.Count(r => r.State == MailboxState.Skipped)} not run, of {_rows.Count}.");
        return new BatchOutcome(results);
    }

    /// <summary>Worth one more try: a network or server problem, or Microsoft not being ready yet. Refusals, permissions and settings are not.</summary>
    internal static bool IsTemporary(Exception ex) =>
        ex is not RefusalException && (ex is HttpRequestException or IOException or TaskCanceledException
            || System.Text.RegularExpressions.Regex.IsMatch(ex.Message, @"\((408|429|500|502|503|504)\)|is not visible through"));

    /// <summary>Turns one finished mailbox copy into its result line: clean, or "needs a look" when anything failed, differed or could not be compared.</summary>
    public static MailboxProgress Summarize(int n, MapRow row, TreeOutcome o)
    {
        if (o.Stopped) return new MailboxProgress(n, row, MailboxState.Skipped, o, "Stopped. Run again to resume; finished items are remembered.");
        var bad = o.Failed > 0 || o.CountMismatches > 0 || (o.Verification?.Different ?? 0) > 0 || (o.Verification?.Unpaired ?? 0) > 0;
        return new MailboxProgress(n, row, bad ? MailboxState.Problems : MailboxState.Done, o,
            bad ? $"{o.Imported} imported, {o.Failed} failed, {o.CountMismatches} folders or settings needing a look" + (o.Verification is { } v ? $", {v.Different} messages differ, {v.Unpaired} not compared" : "")
                : $"{o.Imported} imported, {o.AlreadyDone} already done" + (o.Verification is { } vv ? $", {vv.Identical} of {vv.Paired} identical" + (vv.Earlier > 0 ? $", {vv.Earlier} compared earlier" : "") : "")
                    + (o.Changes is { Count: > 0 } c ? $", {c.Count} source changes (see the report)" : ""));
    }

    /// <summary>Writes the per-mailbox results (with addresses; this is the admin's own report) next to the other reports.</summary>
    public static string SaveResults(BatchOutcome outcome)
    {
        var dir = Path.Combine(AppData.Root, "reports");
        Directory.CreateDirectory(dir);
        var path = Path.Combine(dir, $"batch-{DateTime.Now:yyyyMMdd-HHmmss}.csv");
        string Q(string s) => "\"" + s.Replace("\"", "\"\"") + "\"";
        File.WriteAllLines(path, new[] { "n,source,target,state,message" }.Concat(
            outcome.Results.Select(r => $"{r.Index},{Q(r.Row.Source)},{Q(r.Row.Target)},{r.State},{Q(r.Message)}")));
        return path;
    }
}
