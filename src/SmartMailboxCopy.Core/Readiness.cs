using System.Text.Json;

namespace SmartMailboxCopy;

/// <summary>What a read-only look at one pair of mailboxes found before copying. Row is the pair's number in the list, from 1.</summary>
public sealed record ReadinessFinding(int Row, bool TargetUnreachable, int TargetInboxItems, bool NoTargetArchive, string SourcePurpose, bool NoSourceSettings = false, bool NoTargetSettings = false);

/// <summary>Reads just enough of each pair to say what might go wrong. Nothing is written to either side.</summary>
public static class Readiness
{
    private const string G = GraphHttp.Graph;

    public static async Task<List<ReadinessFinding>> CheckAsync(CopyConfig cfg, IReadOnlyList<MapRow> rows, bool archive, bool needSettings, RunLog log, CancellationToken ct)
    {
        var http = new GraphHttp(log) { Cancel = ct };
        var found = new List<ReadinessFinding>();
        foreach (var (row, n) in rows.Select((r, i) => (r, i + 1)))
        {
            ct.ThrowIfCancellationRequested();
            var src = new TenantSession(SessionRole.Source, cfg.Source with { Upn = row.Source }, true, log);
            var tgt = new TenantSession(SessionRole.Target, cfg.Target with { Upn = row.Target }, true, log);
            log.Hide(row.Source, row.Target);
            foreach (var s in new[] { src, tgt })
                s.Allowed = (m, u) => m == HttpMethod.Get && u.StartsWith($"{G}{s.Me}/");
            var (purposeStatus, purpose, _) = await http.JsonAsync(src, HttpMethod.Get, $"{G}{src.Me}/mailboxSettings/userPurpose");   // needs MailboxSettings.Read; skipped without it
            var (status, settings, _) = await http.JsonAsync(tgt, HttpMethod.Get, $"{G}{tgt.Me}/settings/exchange");
            var inbox = 0; var noArchive = false; var noTargetSettings = false;
            if (status == 200)
            {
                var (st, folder, _) = await http.JsonAsync(tgt, HttpMethod.Get, $"{G}{tgt.Me}/mailFolders/inbox?$select=totalItemCount");
                if (st == 200 && folder.TryGetProperty("totalItemCount", out var c) && c.ValueKind == JsonValueKind.Number) inbox = c.GetInt32();
                // Tried for real rather than read from the token: permissions limited to some mailboxes do not show there. Reading cannot prove the write permission.
                if (needSettings) noTargetSettings = (await http.JsonAsync(tgt, HttpMethod.Get, $"{G}{tgt.Me}/mailboxSettings")).Item1 == 403;
                if (archive)
                {
                    tgt.Allowed = (m, u) => m == HttpMethod.Get && u == $"https://graph.microsoft.com/beta{tgt.Me}/settings/exchange";
                    var (bs, beta, _) = await http.JsonAsync(tgt, HttpMethod.Get, $"https://graph.microsoft.com/beta{tgt.Me}/settings/exchange");
                    noArchive = bs == 200 && !(beta.TryGetProperty("inPlaceArchiveMailboxId", out var a) && a.ValueKind == JsonValueKind.String && a.GetString() != "");
                }
            }
            var kind = purposeStatus == 200 && purpose.ValueKind == JsonValueKind.Object && purpose.TryGetProperty("value", out var v) ? v.GetString() ?? "" : "";
            found.Add(new ReadinessFinding(n, status != 200, inbox, noArchive, kind, needSettings && purposeStatus == 403, noTargetSettings));
        }
        return found;
    }
}
