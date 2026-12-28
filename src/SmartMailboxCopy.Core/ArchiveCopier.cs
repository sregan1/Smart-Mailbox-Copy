using System.Text.Json;

namespace SmartMailboxCopy;

internal sealed record ArchiveOutcome(List<FolderResult> Folders, int Listed, int AlreadyDone, int Imported, int Failed, int Mismatches, long Bytes, List<SourceChange>? Changes = null);

/// <summary>
/// Copies a source in-place archive mailbox into the target's archive mailbox with the import/export API on Graph's beta endpoint
/// (Microsoft documents archive support as a preview). Folders are matched by name; archives have no well-known names.
/// Items are only ever added. There is no duplicate check beyond the resume journal and no field-by-field comparison: counts only.
/// Auxiliary (auto-expanding) archives are not followed; what they hold is reported as failed.
/// The same copy also serves Microsoft 365 group mailboxes (see GroupCopier), on the v1.0 endpoint with the ids given.
/// </summary>
internal sealed class ArchiveCopier
{
    private const string Beta = "https://graph.microsoft.com/beta";
    /// <summary>Set for a group mailbox copy; null for an archive copy.</summary>
    public (string SourceId, string TargetId)? Group { get; init; }
    private string ApiRoot => Group == null ? Beta : GraphHttp.Graph;
    private string What => Group == null ? "Archive" : "Group";
    private readonly GraphHttp _http; private readonly TenantSession _src, _tgt; private readonly CopyConfig _cfg; private readonly TreeOptions _opt; private readonly RunLog _log;
    private readonly Action<string, string, string, string> _issue;
    private readonly SourceScope _ss = new(); private readonly TargetScope _ts = new();

    private sealed record Folder(string Id, string ParentId, string Name, string Type, string Path, List<AdminItem> Items);

    public ArchiveCopier(GraphHttp http, TenantSession src, TenantSession tgt, CopyConfig cfg, TreeOptions opt, RunLog log, Action<string, string, string, string> issue)
    { _http = http; _src = src; _tgt = tgt; _cfg = cfg; _opt = opt; _log = log; _issue = issue; }

    /// <summary>The archive mailbox id, or "" when this mailbox has no archive. Never built from the address, as Microsoft asks.</summary>
    private async Task<string> ArchiveIdAsync(TenantSession s)
    {
        var view = s.Fork("");
        view.Allowed = (m, u) => m == HttpMethod.Get && u == $"{Beta}{s.Me}/settings/exchange";
        var (status, json, body) = await _http.JsonAsync(view, HttpMethod.Get, $"{Beta}{s.Me}/settings/exchange");
        if (status != 200) throw new InvalidOperationException($"Could not look up the {s.Role} archive mailbox ({status}): {GraphHttp.Truncate(body, 200)}");
        return Str(json, "inPlaceArchiveMailboxId");
    }

    public async Task ScanAsync(CancellationToken ct)
    {
        var id = await ArchiveIdAsync(_src);
        if (id == "") { _log.Info("Archive: the source mailbox has no in-place archive."); return; }
        var s = _src.Fork(id, Beta);
        Guards.ApplyArchive(s, _ss, _tgt.Fork("none", Beta), _ts);
        var folders = await EnumerateAsync(s, ct);
        _log.Info($"Archive (source, read only): {folders.Count} folders, {folders.Sum(f => f.Items.Count)} items, about {folders.Sum(f => f.Items.Sum(i => i.Size)) / 1048576.0:0.0} MB.");
    }

    public async Task<ArchiveOutcome> CopyAsync(CancellationToken ct)
    {
        _log.Info(Group == null ? "\n=== Archive mailbox (preview API)" : "\n=== Group mailbox (not documented by Microsoft for this API)");
        var none = new ArchiveOutcome(new(), 0, 0, 0, 0, 0, 0);
        var sourceId = Group?.SourceId ?? await ArchiveIdAsync(_src);
        if (sourceId == "") { _log.Info("Archive: the source mailbox has no in-place archive. Nothing to copy."); return none; }
        var targetId = Group?.TargetId ?? await ArchiveIdAsync(_tgt);
        if (targetId == "")
        {
            _log.Warn("Archive: the source has an in-place archive but the target does not. Turn on the target's archive and run again.");
            _issue("Archive", "", "Archive not copied", "the target mailbox has no in-place archive; turn it on and run again");
            return none with { Mismatches = 1 };
        }
        var src = _src.Fork(sourceId, ApiRoot); var tgt = _tgt.Fork(targetId, ApiRoot);
        Guards.ApplyArchive(src, _ss, tgt, _ts);

        var folders = await EnumerateAsync(src, ct);
        var listed = folders.Sum(f => f.Items.Count);
        _log.Info($"{What}: {folders.Count} folders, {listed} items.");
        if (listed > _opt.MaxItems) throw new InvalidOperationException($"The {What.ToLowerInvariant()} mailbox has {listed} items, more than the limit of {_opt.MaxItems}. Raise the limit (command line: --max).");

        using var journal = new Journal(Group?.SourceId ?? _cfg.Source.Upn, Group == null ? "*archive*" : "*group*", Group?.TargetId ?? _cfg.Target.Upn, _opt.MergeWellKnown ? "*merge*" : _opt.TargetContainer, _opt.Fresh);
        var freshRun = journal.Count == 0;
        var root = $"{ApiRoot}/admin/exchange/mailboxes/{targetId}/folders";
        // container mode copies into one folder of our own; merge mode merges by name from the top
        string? container = _opt.MergeWellKnown ? null : await EnsureFolderAsync(tgt, root, null, _opt.TargetContainer, "IPF.Note");

        var map = new Dictionary<string, string>(); var results = new List<FolderResult>();
        int imported = 0, failed = 0, already = 0, mismatches = 0;
        ImportSession? session = null;
        var present = new SourcePresence();
        foreach (var f in folders) present.Add(f.Id, f.Items);
        var listedFolders = folders.Select(f => new ListedFolder(f.Id, What[..1] + f.Path, f.Items)).ToList();
        CatchUp.Adopt(journal, listedFolders);
        var changes = CatchUp.RecognizeMoves(journal, listedFolders, present);
        var targetListings = new Dictionary<string, HashSet<string>>();
        foreach (var f in folders)
        {
            ct.ThrowIfCancellationRequested();
            var path = What[..1] + f.Path;
            string adminId;
            try { adminId = await EnsureFolderAsync(tgt, root, map.TryGetValue(f.ParentId, out var p) ? p : container, f.Name, f.Type == "" ? "IPF.Note" : f.Type); }
            catch (InvalidOperationException ex)
            {
                _log.Error($"{What.ToLowerInvariant()} folder {path}: could not create the target folder; its {f.Items.Count} items are not copied. {ex.Message}");
                _issue(path, "", "Folder not created", $"its {f.Items.Count} items were not copied");
                failed += f.Items.Count;
                results.Add(new FolderResult(path, f.Name, What.ToLowerInvariant(), f.Items.Count, 0, 0, f.Items.Count, null, "Not created"));
                continue;
            }
            map[f.Id] = adminId;
            var pending = f.Items.Where(i => !journal.IsDone(i.Id)).ToList();
            var updates = new Dictionary<string, JournalEntry>();
            foreach (var i in f.Items)
            {
                if (journal.Get(i.Id) is not { } had || !CatchUp.Changed(had, i)) continue;
                if (_opt.UpdateChanged && had.TargetId != "" && had.TargetChangeKey != "") { updates[i.Id] = had; pending.Add(i); }
                else changes.Add(new SourceChange(path, i.Id, "Changed", "changed in the source since it was copied; the target copy was left as it is"));
            }
            var listed1 = pending.ToDictionary(i => i.Id);
            if (freshRun && !_opt.AllowNonEmpty && !_opt.AllowExisting && pending.Count > 0)
            {
                var there = (await ImportExportApi.ListItemsAsync(_http, tgt, adminId)).Count;
                if (there > 0) throw new InvalidOperationException($"Target {What.ToLowerInvariant()} folder for {path} already holds {there} items. Stopped before importing into it. Use --allow-nonempty to add alongside them.");
            }
            int fImported = 0, fFailed = 0; var fAlready = f.Items.Count - pending.Count;
            foreach (var batch in TreeCopier.BatchBySize(pending, 20, TreeCopier.MaxBatchBytes))
            {
                ct.ThrowIfCancellationRequested();
                var exported = await ImportExportApi.ExportAsync(_http, src, batch.Select(i => i.Id).ToList(), _log);
                foreach (var lost in batch.Select(i => i.Id).ToList().Except(exported.Select(x => x.Id)))
                { fFailed++; _log.Item(path, lost, "failed", "could not be exported from the source mailbox"); _issue(path, lost, "Export failed", "could not be exported from the source mailbox"); }
                foreach (var item in exported)
                {
                    if (session == null || session.NearlyExpired) session = await ImportExportApi.CreateSessionAsync(_http, tgt);
                    var old = updates.GetValueOrDefault(item.Id);
                    Task<ImportResult> Send() => ImportExportApi.ImportAsync(_http, session!, adminId, item.Data, old?.TargetId ?? "", old?.TargetChangeKey ?? "");
                    var r = await Send();
                    if (!r.Ok && r.Status is 401 or 403) { session = await ImportExportApi.CreateSessionAsync(_http, tgt); r = await Send(); }
                    if (r.Ok)
                    {
                        fImported++; journal.MarkDone(item.Id, CatchUp.Copied(f.Id, listed1[item.Id], r.ItemId != "" ? r.ItemId : old?.TargetId ?? "", r.ChangeKey));
                        if (old != null) changes.Add(new SourceChange(path, item.Id, "Updated", "changed in the source; the target copy was updated"));
                        _log.Item(path, item.Id, old == null ? "copied" : "updated");
                    }
                    else { fFailed++; _log.Error($"IMPORT FAILED in {What.ToLowerInvariant()} folder {path}, item {item.Id}: {r.Detail}"); _log.Item(path, item.Id, "failed", r.Detail); _issue(path, item.Id, old == null ? "Import failed" : "Update refused", r.Detail); }
                }
            }
            var there1 = (await ImportExportApi.ListItemsAsync(_http, tgt, adminId)).Select(i => i.Id).ToHashSet();
            targetListings[f.Id] = there1;
            var count = there1.Count;
            var wrong = CatchUp.Reconcile(journal, new ListedFolder(f.Id, path, f.Items), there1, CatchUp.Kept(journal, present), _opt.MergeWellKnown, CatchUp.IdsComparable(journal, targetListings.Values));
            var differs = wrong != null;
            if (differs) { mismatches++; _log.Error($"MISMATCH {What.ToLowerInvariant()} folder {path}: {wrong}"); _issue(path, "", "Items differ", wrong!); }
            imported += fImported; failed += fFailed; already += fAlready;
            results.Add(new FolderResult(path, f.Name, What.ToLowerInvariant(), f.Items.Count, fImported, fAlready, fFailed, count, differs ? "Count differs" : fFailed > 0 ? $"{fFailed} failed" : "Done"));
            _log.Info($"  {What.ToLowerInvariant()} folder {path}: {f.Items.Count} items, {fImported} imported, {fAlready} already done, {fFailed} failed");
        }
        changes.AddRange(CatchUp.Deletions(journal, listedFolders, present));
        return new ArchiveOutcome(results, listed, already, imported, failed, mismatches, folders.Sum(f => f.Items.Sum(i => i.Size)), changes);
    }

    private static readonly HashSet<string> Skip = new(StringComparer.OrdinalIgnoreCase)
    { "conflicts", "syncissues", "localfailures", "serverfailures", "searchfolders", "recoverableitemsroot", "recoverableitemsdeletions", "recoverableitemsversions", "recoverableitemspurges", "outbox" };

    private async Task<List<Folder>> EnumerateAsync(TenantSession s, CancellationToken ct)
    {
        var root = $"{ApiRoot}/admin/exchange/mailboxes/{s.MailboxId}/folders";
        var top = await _http.GetAllAsync(s, root + "?$top=100");
        var ids = top.Select(f => Str(f, "id")).ToHashSet();
        var result = new List<Folder>(); var seen = new HashSet<string>();
        async Task Walk(List<JsonElement> level, string parentId, string parentPath)
        {
            var n = 0;
            foreach (var f in level)
            {
                ct.ThrowIfCancellationRequested();
                var id = Str(f, "id");
                if (id == "" || !seen.Add(id) || Skip.Contains(Str(f, "wellKnownName"))) continue;
                var path = parentPath == "" ? $"{++n}" : $"{parentPath}.{++n}";
                _ss.TreeFolders.Add(id);
                result.Add(new Folder(id, parentId, Str(f, "displayName"), Str(f, "type"), path, await ImportExportApi.ListItemsAsync(_http, s, id)));
                if (f.TryGetProperty("childFolderCount", out var c) && c.ValueKind == JsonValueKind.Number && c.GetInt32() == 0) continue;
                await Walk(await _http.GetAllAsync(s, $"{root}/{id}/childFolders?$top=100"), id, path);
            }
        }
        await Walk(top.Where(f => !ids.Contains(Str(f, "parentFolderId"))).ToList(), "", "");
        return result;
    }

    private async Task<string> EnsureFolderAsync(TenantSession t, string root, string? parentId, string name, string type)
    {
        var createUrl = parentId == null ? root : $"{root}/{parentId}/childFolders";
        var match = (await _http.GetAllAsync(t, createUrl + "?$top=100")).Where(k => string.Equals(Str(k, "displayName"), name, StringComparison.OrdinalIgnoreCase)).ToList();
        if (match.Count > 1) throw new InvalidOperationException("More than one target archive folder has this name; cannot tell which to use.");
        string id;
        if (match.Count == 1) id = Str(match[0], "id");
        else
        {
            var (status, json, body) = await _http.JsonAsync(t, HttpMethod.Post, createUrl, new { displayName = name, type });
            if (status is not (200 or 201)) throw new InvalidOperationException($"HTTP {status}: {GraphHttp.Truncate(body, 200)}");
            id = Str(json, "id");
        }
        _ts.AdminFolders.Add(id);
        return id;
    }

    private static string Str(JsonElement e, string name) =>
        e.ValueKind == JsonValueKind.Object && e.TryGetProperty(name, out var v) && v.ValueKind == JsonValueKind.String ? v.GetString() ?? "" : "";
}
