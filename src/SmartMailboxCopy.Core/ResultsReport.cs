namespace SmartMailboxCopy;

/// <summary>What the report needs besides the results: when it ran, how long it took, and the settings that were used.</summary>
public sealed record ReportInfo(DateTime Started, TimeSpan Took, IReadOnlyList<(string Key, string Value)> Settings, string? Error = null);

/// <summary>
/// The results report for a finished copy, as an Excel workbook. It is the administrator's own file, like the batch results CSV: it holds mailbox
/// addresses and folder names so it is useful to hand to someone, but never mail content (no subjects, senders, recipients or attachment names).
/// Sheets: Summary, Mailboxes, Folders, Needs a look, Left out.
/// </summary>
public static class ResultsReport
{
    public static string DefaultPath()
    {
        var dir = Path.Combine(AppData.Root, "reports");
        Directory.CreateDirectory(dir);
        return Path.Combine(dir, $"migration-report-{DateTime.Now:yyyyMMdd-HHmmss}.xlsx");
    }

    /// <summary>The settings of a run as label and value pairs, in plain English (the report is not translated, like the logs and CSV files).</summary>
    public static IReadOnlyList<(string Key, string Value)> DescribeSettings(TreeOptions o)
    {
        var s = new List<(string, string)>();
        string Yes(bool b) => b ? "Yes" : "No";
        if (o.PimOnly) s.Add(("What was copied", "Calendar events and contacts only"));
        else
        {
            s.Add(("Where mail went", o.MergeWellKnown ? "Merged into the target's real folders (Inbox, Sent Items, ...)" : $"Into one new folder in each target mailbox: {o.TargetContainer}"));
            s.Add(("Calendar events and contacts", o.IncludePim ? "Copied" : "Not copied"));
            s.Add(("Tasks, notes and journal", o.IncludeOther ? "Copied" : "Not copied"));
            s.Add(("In-place archive", o.IncludeArchive ? "Copied (preview API; counted, not compared)" : "Not copied"));
            s.Add(("Categories and mailbox settings", o.IncludeSettings ? "Copied; automatic replies left switched off" : "Not copied"));
            s.Add(("Recoverable Items (deleted mail)", o.IncludeRecoverable ? $"Copied into the '{TreeCopier.RecoveredFolderName}' folder" : "Not copied"));
            s.Add(("Inbox rules", o.IncludeRules ? "Copied, switched off for review" : "Not copied"));
            s.Add(("Skip mail already in the target", Yes(o.Dedupe)));
            s.Add(("Compare every message afterwards", o.Verify && o.ReverifyAll ? "Yes, including those compared before" : Yes(o.Verify)));
            s.Add(("Update copies of items changed in the source", Yes(o.UpdateChanged)));
            var left = o.ExcludeWellKnown.OrderBy(x => x).ToList(); if (o.ExcludeUserFolders) left.Add("folders the person created");
            s.Add(("Folders left out", left.Count == 0 ? "None" : string.Join(", ", left)));
            s.Add(("Only mail created on or after", o.CreatedOnOrAfter is { } d ? d.ToLocalTime().ToString("yyyy-MM-dd") : "No date limit"));
            s.Add(("Largest message copied", o.MaxItemBytes > 0 ? $"{o.MaxItemBytes / 1048576} MB" : "No size limit"));
            if (o.ExcludeFolderNames.Count > 0) s.Add(("Folders left out by name", string.Join("; ", o.ExcludeFolderNames.OrderBy(x => x))));
            if (o.Fresh) s.Add(("Started over", "Yes: the earlier resume record was ignored"));
            if (o.MergeWellKnown) s.Add(("Add alongside mail already in the target", Yes(o.AllowNonEmpty)));
        }
        if (o.IncludePim && o.LeaveOutPimNames.Count > 0) s.Add(("Calendars and contact folders left out", string.Join("; ", o.LeaveOutPimNames.OrderBy(x => x))));
        s.Add(("Access", o.AppOnly ? "Application permissions (nobody signed in as the mailbox owners)" : "Signed-in account"));
        s.Add(("Outbox", "Never copied: unsent mail could be sent by Outlook if it landed in a live Outbox"));
        return s;
    }

    /// <summary>Writes the workbook and returns its path.</summary>
    public static string SaveExcel(IReadOnlyList<MailboxProgress> results, ReportInfo info, string? path = null)
    {
        path ??= DefaultPath();
        var sheets = new List<XlsxSheet> { Summary(results, info), Mailboxes(results), Folders(results), Problems(results, info), Changes(results), LeftOut(results) };
        XlsxWriter.Save(path, sheets);
        return path;
    }

    private static XCell T(string? s, int style = 0) => new(s ?? "", style);
    private static XCell N(long n) => new(n, XlsxStyle.Number);
    private static XCell Header(string s) => new(s, XlsxStyle.Header);
    private static XCell[] HeaderRow(params string[] names) => names.Select(Header).ToArray();

    private static int StateStyle(MailboxState s) => s switch { MailboxState.Done => XlsxStyle.Good, MailboxState.Problems => XlsxStyle.Warn, MailboxState.Failed => XlsxStyle.Bad, _ => XlsxStyle.Warn };
    private static string StateName(MailboxState s) => s switch
    {
        MailboxState.Done => "Copied", MailboxState.Problems => "Needs a look", MailboxState.Failed => "Failed", MailboxState.Skipped => "Not run", MailboxState.Running => "Interrupted", _ => "Waiting"
    };

    private static string KindName(string wellKnown) => wellKnown switch
    {
        "" => "Folder the person created", "inbox" => "Inbox", "sentitems" => "Sent Items", "drafts" => "Drafts", "deleteditems" => "Deleted Items", "junkemail" => "Junk Email",
        "archive" => "Archive", "calendar" => "Calendar", "contacts" => "Contacts", _ => wellKnown
    };

    private static string Duration(TimeSpan t) => t.TotalHours >= 1 ? $"{(int)t.TotalHours} h {t.Minutes} min" : t.TotalMinutes >= 1 ? $"{Math.Round(t.TotalMinutes)} min" : "under a minute";

    private static XlsxSheet Summary(IReadOnlyList<MailboxProgress> results, ReportInfo info)
    {
        var sh = new XlsxSheet("Summary") { TableLayout = false, ColumnWidths = new[] { 44.0, 90.0 } };
        var oc = results.Select(r => r.Outcome).Where(x => x != null).Select(x => x!).ToList();
        int Count(MailboxState st) => results.Count(r => r.State == st);
        var done = Count(MailboxState.Done); var prob = Count(MailboxState.Problems); var fail = Count(MailboxState.Failed); var notRun = Count(MailboxState.Skipped);
        var v = oc.Where(x => x.Verification != null).Select(x => x.Verification!).ToList();
        var clean = info.Error == null && results.Count > 0 && prob == 0 && fail == 0 && notRun == 0 && oc.Sum(x => x.Failed) == 0 && v.Sum(x => x.Different + x.Unpaired) == 0;
        var overall = info.Error != null ? "Stopped by an error" : clean ? "Complete: everything copied" : fail > 0 ? "Finished with failures" : notRun > 0 && prob == 0 ? "Stopped early" : "Finished: some mailboxes need a look";

        sh.Add(T("Smart Mailbox Copy: results report", XlsxStyle.Title));
        sh.Add();
        sh.Add(T("Result", XlsxStyle.Label), T(overall, clean ? XlsxStyle.Good : fail > 0 || info.Error != null ? XlsxStyle.Bad : XlsxStyle.Warn));
        if (info.Error != null) sh.Add(T("Error", XlsxStyle.Label), T(info.Error, XlsxStyle.Wrap));
        sh.Add(T("Started", XlsxStyle.Label), T(info.Started.ToString("yyyy-MM-dd HH:mm")));
        sh.Add(T("Took", XlsxStyle.Label), T(Duration(info.Took)));
        sh.Add();
        sh.Add(T("Mailboxes", XlsxStyle.Title));
        sh.Add(T("In this run", XlsxStyle.Label), N(results.Count));
        sh.Add(T("Copied cleanly", XlsxStyle.Label), N(done));
        sh.Add(T("Need a look", XlsxStyle.Label), N(prob));
        sh.Add(T("Failed", XlsxStyle.Label), N(fail));
        sh.Add(T("Not run", XlsxStyle.Label), N(notRun));
        sh.Add();
        sh.Add(T("Messages and items", XlsxStyle.Title));
        sh.Add(T("Copied", XlsxStyle.Label), N(oc.Sum(x => x.Imported)));
        sh.Add(T("Already there (skipped)", XlsxStyle.Label), N(oc.Sum(x => x.AlreadyDone)));
        sh.Add(T("Failed", XlsxStyle.Label), N(oc.Sum(x => x.Failed)));
        sh.Add(T("Folders with different item counts", XlsxStyle.Label), N(oc.Sum(x => x.CountMismatches)));
        sh.Add(T("Data size (MB, before copying)", XlsxStyle.Label), N((long)Math.Round(oc.Sum(x => x.Bytes) / 1048576.0)));
        sh.Add();
        sh.Add(T("Comparison with the source", XlsxStyle.Title));
        if (v.Count == 0) sh.Add(T("Compared", XlsxStyle.Label), T("Not run"));
        else
        {
            sh.Add(T("Compared", XlsxStyle.Label), N(v.Sum(x => x.Paired)));
            sh.Add(T("Identical on every compared field", XlsxStyle.Label), N(v.Sum(x => x.Identical)));
            sh.Add(T("Different in at least one field", XlsxStyle.Label), N(v.Sum(x => x.Different)));
            sh.Add(T("Could not be compared", XlsxStyle.Label), N(v.Sum(x => x.Unpaired)));
            sh.Add(T("Compared by an earlier run and unchanged", XlsxStyle.Label), N(v.Sum(x => x.Earlier)));
        }
        sh.Add();
        sh.Add(T("Settings used", XlsxStyle.Title));
        foreach (var (k, val) in info.Settings) sh.Add(T(k, XlsxStyle.Label), T(val, XlsxStyle.Wrap));
        sh.Add();
        sh.Add(T("About this file", XlsxStyle.Label), T("It lists mailbox addresses and folder names, so keep it as private as the mailboxes themselves. It never contains mail content: no subjects, senders, recipients or attachment names. Contacts and calendar items are counted and reconciled but not compared field by field.", XlsxStyle.Wrap));
        return sh;
    }

    private static XlsxSheet Mailboxes(IReadOnlyList<MailboxProgress> results)
    {
        var sh = new XlsxSheet("Mailboxes") { ColumnWidths = new[] { 5.0, 34, 34, 14, 9, 11, 11, 11, 9, 12, 11, 11, 9, 11, 11, 70 } };
        sh.Add(HeaderRow("#", "Source mailbox", "Target mailbox", "Result", "Folders", "Items in source", "Copied", "Already there", "Failed", "Folders with different counts",
            "Identical", "Compared", "Differ", "Not compared", "Size (MB)", "Notes"));
        foreach (var r in results)
        {
            var o = r.Outcome; var v = o?.Verification;
            sh.Add(N(r.Index), T(r.Row.Source), T(r.Row.Target), T(StateName(r.State), StateStyle(r.State)),
                o == null ? T("") : N(o.Folders), o == null ? T("") : N(o.Listed), o == null ? T("") : N(o.Imported), o == null ? T("") : N(o.AlreadyDone), o == null ? T("") : N(o.Failed), o == null ? T("") : N(o.CountMismatches),
                v == null ? T("") : N(v.Identical), v == null ? T("") : N(v.Paired), v == null ? T("") : N(v.Different), v == null ? T("") : N(v.Unpaired),
                o == null ? T("") : N((long)Math.Round(o.Bytes / 1048576.0)), T(r.State == MailboxState.Done ? "" : r.Message, XlsxStyle.Wrap));
        }
        return sh;
    }

    private static XlsxSheet Folders(IReadOnlyList<MailboxProgress> results)
    {
        var sh = new XlsxSheet("Folders") { ColumnWidths = new[] { 5.0, 34, 9, 34, 22, 11, 11, 11, 9, 11, 16 } };
        sh.Add(HeaderRow("#", "Source mailbox", "Position", "Folder", "Kind", "Items in source", "Copied", "Already there", "Failed", "Items in target", "Status"));
        foreach (var r in results)
            foreach (var f in r.Outcome?.FolderResults ?? Array.Empty<FolderResult>())
                sh.Add(N(r.Index), T(r.Row.Source), T(f.Path), T(f.Name), T(KindName(f.Kind)), N(f.Items), N(f.Copied), N(f.AlreadyDone), N(f.Failed),
                    f.TargetCount is { } tc ? N(tc) : T(""), T(f.Status, f.Status == "Done" ? XlsxStyle.Good : f.Status is "Left out" or "Not copied" ? XlsxStyle.Normal : XlsxStyle.Bad));
        return sh;
    }

    private static XlsxSheet Problems(IReadOnlyList<MailboxProgress> results, ReportInfo info)
    {
        var sh = new XlsxSheet("Needs a look") { ColumnWidths = new[] { 5.0, 34, 9, 52, 22, 90 } };
        sh.Add(HeaderRow("#", "Source mailbox", "Folder position", "Item id (opaque)", "Problem", "Detail"));
        var any = false;
        if (info.Error != null) { sh.Add(T(""), T(""), T(""), T(""), T("Run stopped", XlsxStyle.Bad), T(info.Error, XlsxStyle.Wrap)); any = true; }
        foreach (var r in results)
        {
            if (r.State is MailboxState.Failed or MailboxState.Skipped) { sh.Add(N(r.Index), T(r.Row.Source), T(""), T(""), T(r.State == MailboxState.Failed ? "Mailbox failed" : "Not run", r.State == MailboxState.Failed ? XlsxStyle.Bad : XlsxStyle.Warn), T(r.Message, XlsxStyle.Wrap)); any = true; }
            if (r.Outcome?.Verification is { Different: > 0 } vv) { sh.Add(N(r.Index), T(r.Row.Source), T(""), T(""), T("Messages differ", XlsxStyle.Warn), T($"{vv.Different} copied messages differ from their source in at least one field. The full log names the fields (never the content).", XlsxStyle.Wrap)); any = true; }
            foreach (var i in r.Outcome?.Issues ?? Array.Empty<ItemIssue>()) { sh.Add(N(r.Index), T(r.Row.Source), T(i.Folder), T(i.ItemId), T(i.What, XlsxStyle.Bad), T(i.Detail, XlsxStyle.Wrap)); any = true; }
        }
        if (!any) sh.Add(T(""), T(""), T(""), T(""), T("Nothing", XlsxStyle.Good), T("No item failed, no folder count differed and nothing was left uncompared."));
        return sh;
    }

    private static XlsxSheet Changes(IReadOnlyList<MailboxProgress> results)
    {
        var sh = new XlsxSheet("Changes") { ColumnWidths = new[] { 5.0, 34, 9, 52, 12, 90 } };
        sh.Add(HeaderRow("#", "Source mailbox", "Folder position", "Item id (opaque)", "What", "Detail"));
        foreach (var r in results)
            foreach (var c in r.Outcome?.Changes ?? Array.Empty<SourceChange>()) sh.Add(N(r.Index), T(r.Row.Source), T(c.Folder), T(c.ItemId), T(c.What), T(c.Detail, XlsxStyle.Wrap));
        if (sh.Rows.Count == 1) sh.Add(T(""), T(""), T(""), T(""), T("Nothing"), T("No already copied item had changed, moved or been deleted in the source, and no mailbox setting was changed."));
        return sh;
    }

    private static XlsxSheet LeftOut(IReadOnlyList<MailboxProgress> results)
    {
        var sh = new XlsxSheet("Left out") { ColumnWidths = new[] { 5.0, 34, 120 } };
        sh.Add(HeaderRow("#", "Source mailbox", "Folder position, kind and reason"));
        foreach (var r in results)
            foreach (var s in r.Outcome?.Skipped ?? Array.Empty<string>()) sh.Add(N(r.Index), T(r.Row.Source), T(s, XlsxStyle.Wrap));
        if (sh.Rows.Count == 1) sh.Add(T(""), T(""), T("No folder was left out."));
        return sh;
    }
}
