namespace SmartMailboxCopy;

/// <summary>
/// Copies a Microsoft 365 group mailbox into another group's mailbox (app-only). Microsoft does not document group mailboxes for
/// the import/export API, so this can stop working without notice. Groups are named by their ExchangeGuid, which only Exchange
/// PowerShell reports. Folders are matched by name, items are only added, and counts are compared, not fields.
/// </summary>
public sealed class GroupCopier
{
    private readonly CopyConfig _cfg; private readonly TreeOptions _opt; private readonly RunLog _log;
    public GroupCopier(CopyConfig cfg, TreeOptions opt, RunLog log) { _cfg = cfg; _opt = opt; _log = log; }

    // Offline tests only.
    internal HttpMessageHandler? Handler { get; init; }
    internal Func<Task<string>>? TokenOverride { get; init; }

    public async Task<TreeOutcome> RunAsync(Guid sourceGroup, Guid targetGroup, CancellationToken ct = default)
    {
        if (!_opt.AppOnly) throw new InvalidOperationException("Group mailboxes can only be copied with application permissions (--app-only).");
        if (sourceGroup == targetGroup) throw new InvalidOperationException("The source and target group are the same mailbox.");
        _log.Hide(_cfg.Source.ClientSecret, _cfg.Target.ClientSecret);
        var sourceId = $"MBX:{sourceGroup}@{_cfg.Source.Tenant}"; var targetId = $"MBX:{targetGroup}@{_cfg.Target.Tenant}";
        using var awake = new KeepAwake();
        var http = new GraphHttp(_log, Handler) { Cancel = ct };
        var src = new TenantSession(SessionRole.Source, _cfg.Source, true, _log) { TokenOverride = TokenOverride };
        var tgt = new TenantSession(SessionRole.Target, _cfg.Target, true, _log) { TokenOverride = TokenOverride };

        await RefuseProtectedAsync(http, tgt, targetGroup);

        var issues = new List<ItemIssue>();
        var copier = new ArchiveCopier(http, src, tgt, _cfg, _opt, _log, (f, i, w, d) => issues.Add(new ItemIssue(f, i, w, d))) { Group = (sourceId, targetId) };
        var r = await copier.CopyAsync(ct);
        _log.Info($"Group: {r.Imported} imported, {r.AlreadyDone} already done, {r.Failed} failed, {r.Mismatches} folders with a different count.");
        return new TreeOutcome(r.Folders.Count, 0, r.Listed, r.AlreadyDone, r.Imported, r.Failed, r.Mismatches, null, r.Bytes, r.Folders, issues, Changes: r.Changes);
    }

    /// <summary>A mistyped guid could name a person's mailbox, so the target is compared with every protected mailbox first.</summary>
    private async Task RefuseProtectedAsync(GraphHttp http, TenantSession tgt, Guid targetGroup)
    {
        var view = tgt.Fork("");
        view.Allowed = (m, u) => m == HttpMethod.Get && ((u.StartsWith($"{GraphHttp.Graph}/users/") && u.EndsWith("/settings/exchange")) || u.StartsWith($"{GraphHttp.Graph}/users?$filter="));
        foreach (var upn in _cfg.Protected ?? Enumerable.Empty<string>())
        {
            _log.Hide(upn);
            var (status, json, _) = await http.JsonAsync(view, HttpMethod.Get, $"{GraphHttp.Graph}/users/{Uri.EscapeDataString(upn).Replace("%40", "@")}/settings/exchange");
            if (status == 404)
            {
                // the entry may be a mail address or alias that differs from the sign-in name: find the user who has it
                var q = Uri.EscapeDataString($"proxyAddresses/any(a:a eq 'smtp:{upn.Replace("'", "''")}')").Replace("%40", "@");
                var (fs, found, _) = await http.JsonAsync(view, HttpMethod.Get, $"{GraphHttp.Graph}/users?$filter={q}&$select=id");
                if (fs != 200) throw new InvalidOperationException($"Could not check a protected mailbox ({fs}), so nothing was copied.");
                var ids = found.GetProperty("value").EnumerateArray().Select(u => u.GetProperty("id").GetString()!).ToList();
                if (ids.Count == 0) continue;   // no user in the target tenant answers to this address
                (status, json, _) = await http.JsonAsync(view, HttpMethod.Get, $"{GraphHttp.Graph}/users/{ids[0]}/settings/exchange");
                if (status == 404) continue;   // that user has no mailbox
            }
            if (status != 200) throw new InvalidOperationException($"Could not check a protected mailbox ({status}), so nothing was copied.");
            if (json.GetProperty("primaryMailboxId").GetString()!.Contains(targetGroup.ToString(), StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("The target id belongs to a mailbox listed in protectedMailboxes. It is refused as a copy target.");
        }
    }
}
