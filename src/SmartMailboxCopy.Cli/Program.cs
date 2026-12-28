using SmartMailboxCopy;

const string Usage = """
    Smart Mailbox Copy: copy a mail folder between Exchange Online mailboxes (same or different tenant).

    Usage:
      SmartMailboxCopyCli copy --source-folder <name> --target-folder <name> [options]
      SmartMailboxCopyCli copy-tree (--target-container <name> | --merge-wellknown) [options]
          Copies the whole mail folder tree into a new container folder (--max is the total for the tree, default 500).
      SmartMailboxCopyCli list-mailboxes --side source|target [--kind users|resources|guests|all] [--domain <d>] [--contains <text>]
                                      [--enabled-only] [--map-to-domain <d> --out <map.csv>] [--app-only]
          Lists the tenant's mailboxes (read only). With --map-to-domain and --out it also writes a source,target map
          (user@old.com becomes user@<d>) that you can edit and pass to copy-batch.
      SmartMailboxCopyCli copy-batch --map <map.csv> (--target-container <name> | --merge-wellknown) --app-only [options]
      SmartMailboxCopyCli copy-batch --migration <file.smcmigration> --app-only [options]
          Runs a plan saved from the app (mailboxes, matches and options). Credentials still come from the config file. Anything you also
          give on the command line overrides the file.
          Copies every mailbox in the map, each as a copy-tree run (one after another unless --parallel is given). Needs --app-only: a signed-in person can only reach their own mailbox.

      SmartMailboxCopyCli copy-group --source-group <guid> --target-group <guid> --app-only [--allow-nonempty] [--max <n>] [--fresh]
          Copies a Microsoft 365 group mailbox into another group's mailbox, folders matched by name. The guid is the group's
          ExchangeGuid (Exchange Online PowerShell: Get-UnifiedGroup <name> | fl ExchangeGuid). Microsoft does not document group
          mailboxes for this API. Items are only added; counts are compared, not fields. Files and Teams chats are not included.

    Options:
      --config <path>       Config file (default: smartmailboxcopy.config.json, searched upward from the current folder)
      --max <n>              Refuse a source folder or tree with more than n items (defaults: copy 100, copy-tree 500, copy-batch 100000)
      --app-only             Use application permissions (client secrets) instead of interactive sign-in
      --allow-existing       Import into a destination folder that already exists
      --fresh                Ignore the resume journal and start over
      --include-rooms        (copy-tree) Include room/equipment/shared mailboxes. Off by default; not supported yet, stops with a message
      --merge-wellknown      (copy-tree) Instead of a container: Inbox, Sent Items, Drafts, Deleted Items, Junk and Archive go into the
                             target's real folders; other folders are recreated beside/under them. Adds mail only, never changes or deletes.
                             Refuses a target folder that already holds mail unless --allow-nonempty is also given.
      --allow-nonempty       (copy-tree --merge-wellknown) Add alongside mail that is already in the target's folders
      --include-pim          (copy-tree --merge-wellknown) Also copy the default Contacts and Calendar into the target's default ones, and additional
                             calendars and contact folders by name (counted and reconciled; not compared field by field). --no-extra-pim limits it to the defaults.
      --include-other        (copy-tree --merge-wellknown) Also copy tasks, notes and journal folders
      --include-archive      (copy-tree, copy-batch) Also copy the in-place archive into the target's archive (preview API; counted, not compared)
      --include-rules        (copy-tree, copy-batch) Also copy Inbox rules; every one is created switched off for review
      --include-settings     (copy-tree, copy-batch) Also copy category colors, time zone, language, working hours, Focused Inbox choices and automatic
                             reply texts (left switched off)
      --include-recoverable  (copy-tree, copy-batch) Also copy mail in Recoverable Items (deleted and purged) into a "Recovered items" folder
      --update-changed       (copy-tree, copy-batch) On a later run, overwrite copies this tool made when the source item has changed. Refused when the
                             target copy was changed too.
      --verify-all           (copy-tree, copy-batch) Compare every message again, including those an earlier run found identical
      --keep-logs-days <n>   Delete log files older than n days before starting (default: keep everything)
      --exclude-folders <list>  (copy-tree, copy-batch) Leave out top-level folders and everything under them: any of inbox, sentitems,
                             drafts, deleteditems, junkemail, archive, outbox, user (the person's own top-level folders). Comma separated.
      --exclude-folder-names <list>  (copy-tree, copy-batch) Leave out top-level folders by exact name (with everything under them), separated by
                             semicolons. For example a big test folder that should not be part of this copy.
      --since <date>        (copy-tree, copy-batch) Only mail created on or after this date (yyyy-MM-dd). Does not apply to contacts and calendar.
      --max-item-mb <n>      (copy-tree, copy-batch) Skip mail items larger than n MB. Does not apply to contacts and calendar.
      --exclude-calendars <list>  (with --include-pim) Names of additional calendars or contact folders to leave out, separated by semicolons
                             (for example a subscribed holiday calendar). A contact folder takes its subfolders with it.
      --no-extra-pim         (with --include-pim) Copy only the default Calendar and Contacts, not additional calendars and contact folders
      --pim-only             (with --merge-wellknown --include-pim) Copy only the default Contacts and Calendar; no mail at all
      --no-dedupe            (copy-tree) Do not skip source messages whose internet message id is already in the target folder
                             (by default a re-run, or a lost resume journal, cannot duplicate mail)
      --scan                 (copy-tree) Read-only look at the source folder tree and counts; the target is not touched
      --verbose              Also show the request-by-request trace on screen (it is always written to the log file)
      --parallel <n>         (copy-batch) Copy n mailboxes at the same time, 1 to 4 (default 1). Each mailbox already copies several items at once and
                             Microsoft also limits one app per tenant, so start with 2 and watch the throttle warnings in the log.
      --no-verify            Skip the field-by-field comparison afterwards (copy and copy-tree)

    The source mailbox is only ever read. Both accounts are checked against the config before anything happens.
    """;

if (args.Length == 0 || args[0] is "-h" or "--help" or "help") { Console.WriteLine(Usage); return args.Length == 0 ? 1 : 0; }
if (args[0] is not ("copy" or "copy-tree" or "list-mailboxes" or "copy-batch" or "copy-group")) { Console.WriteLine($"Unknown command '{args[0]}'.\n\n{Usage}"); return 1; }
// A migration file saved by the app supplies the map and the options; whatever is also typed on the command line wins.
string? migrationMap = null;
var migrationProtected = new List<string>();
if (args.Contains("--migration"))
{
    var mp = args[Array.IndexOf(args, "--migration") is var mi && mi + 1 < args.Length ? mi + 1 : 0];
    if (args[0] != "copy-batch" || mp.StartsWith("--") || !File.Exists(mp)) { Console.WriteLine($"--migration <file> works with copy-batch and needs an existing .smcmigration file.\n\n{Usage}"); return 1; }
    try
    {
        using var doc = System.Text.Json.JsonDocument.Parse(File.ReadAllText(mp)); var m = doc.RootElement;
        string Sv(string n) => m.TryGetProperty(n, out var v) && v.ValueKind == System.Text.Json.JsonValueKind.String ? v.GetString() ?? "" : "";
        bool Bv(string n, bool d) => m.TryGetProperty(n, out var v) && v.ValueKind is System.Text.Json.JsonValueKind.True or System.Text.Json.JsonValueKind.False ? v.GetBoolean() : d;
        var rowsText = new List<string> { "source,target" };
        if (m.TryGetProperty("Mailboxes", out var mb) && mb.ValueKind == System.Text.Json.JsonValueKind.Array)
            foreach (var r in mb.EnumerateArray())
            {
                var src = r.TryGetProperty("Source", out var a) ? a.GetString() ?? "" : ""; var dst = r.TryGetProperty("Target", out var b) ? b.GetString() ?? "" : "";
                if (src != "" && dst != "") rowsText.Add($"{src},{dst}");   // a row with no match yet is left out, as in the app
            }
        migrationMap = Path.Combine(Path.GetTempPath(), $"smc-migration-{Guid.NewGuid():N}.csv");
        File.WriteAllLines(migrationMap, rowsText);
        AppDomain.CurrentDomain.ProcessExit += (_, _) => { try { File.Delete(migrationMap); } catch { } };
        var extra = new List<string> { "--map", migrationMap };
        void Opt2(string name, string value) { if (!args.Contains(name) && value != "") extra.AddRange(new[] { name, value }); }
        void Flag2(string name) { if (!args.Contains(name)) extra.Add(name); }
        var pimOnlyM = Bv("PimOnly", false); var mergeM = pimOnlyM || Bv("Merge", false);
        if (!args.Contains("--merge-wellknown") && !args.Contains("--target-container"))
        {
            if (mergeM) Flag2("--merge-wellknown"); else Opt2("--target-container", Sv("ContainerName"));
        }
        if (pimOnlyM) { Flag2("--pim-only"); Flag2("--include-pim"); } else if (mergeM && Bv("IncludePim", true)) Flag2("--include-pim");
        if (mergeM && Bv("IncludeOther", false)) Flag2("--include-other");
        if (Bv("IncludeArchive", false)) Flag2("--include-archive");
        if (Bv("IncludeRules", false)) Flag2("--include-rules");
        if (Bv("IncludeSettings", false)) Flag2("--include-settings");
        if (Bv("IncludeRecoverable", false)) Flag2("--include-recoverable");
        if (Bv("UpdateChanged", false)) Flag2("--update-changed");
        if (Bv("ReverifyAll", false)) Flag2("--verify-all");
        if (!Bv("Dedupe", true)) Flag2("--no-dedupe");
        if (!Bv("Verify", true)) Flag2("--no-verify");
        if (mergeM && Bv("AllowNonEmpty", false)) Flag2("--allow-nonempty");
        if (m.TryGetProperty("LeaveOutFolders", out var lf) && lf.ValueKind == System.Text.Json.JsonValueKind.Array) Opt2("--exclude-folders", string.Join(",", lf.EnumerateArray().Select(x => x.GetString() ?? "").Where(x => x != "")));
        Opt2("--since", Sv("Since"));
        string[] List2(string n) => m.TryGetProperty(n, out var v) && v.ValueKind == System.Text.Json.JsonValueKind.Array ? v.EnumerateArray().Select(x => x.GetString() ?? "").Where(x => x != "").ToArray() : Array.Empty<string>();
        Opt2("--exclude-calendars", string.Join(";", List2("LeaveOutCalendars")));
        migrationProtected.AddRange(List2("ProtectedMailboxes"));   // added to the config's own list, never replacing it
        if (m.TryGetProperty("MaxMb", out var mmv) && mmv.ValueKind == System.Text.Json.JsonValueKind.Number) Opt2("--max-item-mb", mmv.GetInt32().ToString());
        if (m.TryGetProperty("Parallel", out var pv) && pv.ValueKind == System.Text.Json.JsonValueKind.Number) Opt2("--parallel", pv.GetInt32().ToString());
        args = args.Concat(extra).ToArray();
        Console.WriteLine($"Using the migration file: {rowsText.Count - 1} mailboxes and its options (options typed here override it).");
    }
    catch (Exception ex) when (ex is System.Text.Json.JsonException or IOException) { Console.WriteLine($"The migration file could not be read: {ex.Message}"); return 1; }
}
var group = args[0] == "copy-group"; var list = args[0] == "list-mailboxes"; var batch = args[0] == "copy-batch";
var tree = args[0] == "copy-tree" || batch;

string? Opt(string name) { var i = Array.IndexOf(args, name); return i >= 0 && i + 1 < args.Length ? args[i + 1] : null; }
bool Flag(string name) => args.Contains(name);

var sourceFolder = Opt("--source-folder"); var targetFolder = Opt("--target-folder"); var container = Opt("--target-container");
var merge = Flag("--merge-wellknown");
if (batch && !Flag("--app-only")) { Console.WriteLine($"copy-batch needs --app-only. A signed-in person can only reach their own mailbox; copying other people's mailboxes uses application permissions.\n\n{Usage}"); return 1; }
if (batch && string.IsNullOrWhiteSpace(Opt("--map"))) { Console.WriteLine($"copy-batch needs --map <file.csv> (source,target per line). Make one with list-mailboxes --map-to-domain.\n\n{Usage}"); return 1; }
if (tree && merge == !string.IsNullOrWhiteSpace(container))
{ Console.WriteLine($"copy-tree needs exactly one of --target-container <name> or --merge-wellknown.\n\n{Usage}"); return 1; }
Guid sourceGroup = default, targetGroup = default;
if (group && (!Flag("--app-only") || !Guid.TryParse(Opt("--source-group"), out sourceGroup) || !Guid.TryParse(Opt("--target-group"), out targetGroup)))
{ Console.WriteLine($"copy-group needs --app-only, --source-group <guid> and --target-group <guid>.\n\n{Usage}"); return 1; }
if (!tree && !list && !group && (string.IsNullOrWhiteSpace(sourceFolder) || string.IsNullOrWhiteSpace(targetFolder)))
{ Console.WriteLine($"--source-folder and --target-folder are required.\n\n{Usage}"); return 1; }

var appOnly = Flag("--app-only");
var parallel = 1;
if (Opt("--parallel") is { } parText && (!int.TryParse(parText, out parallel) || parallel < 1 || parallel > BatchCopier.MaxParallelism))
{ Console.WriteLine($"--parallel needs a number from 1 to {BatchCopier.MaxParallelism}."); return 1; }
if (Flag("--parallel") && !batch) { Console.WriteLine("--parallel only applies to copy-batch."); return 1; }
var exTokens = (Opt("--exclude-folders") ?? "").Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries).Select(x => x.ToLowerInvariant()).ToList();
var knownEx = new[] { "inbox", "sentitems", "drafts", "deleteditems", "junkemail", "archive", "outbox", "user" };
if (exTokens.FirstOrDefault(x => !knownEx.Contains(x)) is { } badEx) { Console.WriteLine($"--exclude-folders: '{badEx}' is not one of {string.Join(", ", knownEx)}."); return 1; }
var leaveOutPim = (Opt("--exclude-calendars") ?? "").Split(';', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries).ToHashSet(StringComparer.OrdinalIgnoreCase);
var exNames = (Opt("--exclude-folder-names") ?? "").Split(';', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries).ToHashSet(StringComparer.OrdinalIgnoreCase);
var exUser = exTokens.Contains("user"); var exWk = exTokens.Where(x => x != "user").ToHashSet(StringComparer.OrdinalIgnoreCase);
DateTime? since = null;
if (Opt("--since") is { } sinceText)
{
    if (!DateTime.TryParse(sinceText, System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.AssumeLocal | System.Globalization.DateTimeStyles.AdjustToUniversal, out var sd)) { Console.WriteLine("--since needs a date such as 2025-01-01."); return 1; }
    since = sd;
}
long maxBytes = long.TryParse(Opt("--max-item-mb"), out var mm) && mm > 0 ? mm * 1048576 : 0;
var configPath = Opt("--config") ?? CopyConfig.Find(Directory.GetCurrentDirectory()) ?? CopyConfig.Find(AppContext.BaseDirectory);
if (configPath == null) { Console.WriteLine($"{CopyConfig.FileName} not found. Copy smartmailboxcopy.config.sample.json and fill it in."); return 1; }

CopyConfig config;
try { config = CopyConfig.Load(configPath, appOnly, needAccounts: !(appOnly && (list || batch || group))); }
catch (Exception ex) { Console.WriteLine(ex.Message); return 1; }
if (migrationProtected.Count > 0) config = config with { Protected = (config.Protected ?? Array.Empty<string>()).Union(migrationProtected, StringComparer.OrdinalIgnoreCase).ToList() };

using var cts = new CancellationTokenSource();
Console.CancelKeyPress += (_, e) => { e.Cancel = true; cts.Cancel(); };

if (int.TryParse(Opt("--keep-logs-days"), out var keepDays)) RunLog.Prune(keepDays);
var log = new RunLog(verbose: Flag("--verbose"));
log.Info($"Smart Mailbox Copy: {args[0]}. Full log: {log.FullLogPath}");
log.Info($"Errors and warnings only: {log.ErrorLogPath}");
AppDomain.CurrentDomain.UnhandledException += (_, e) => log.Error("Unhandled exception", e.ExceptionObject as Exception);
var exitCode = 0;
var runStart = DateTime.Now;
try
{
    if (list)
    {
        var sideName = Opt("--side") ?? "";
        if (sideName is not ("source" or "target")) { Console.WriteLine("list-mailboxes needs --side source or --side target."); return 1; }
        var kindArg = Opt("--kind") ?? "users";
        var kinds = kindArg switch
        {
            "users" => new HashSet<MailboxKind> { MailboxKind.User }, "resources" => new HashSet<MailboxKind> { MailboxKind.UnlicensedResource },
            "guests" => new HashSet<MailboxKind> { MailboxKind.Guest }, "all" => new HashSet<MailboxKind>(),
            _ => throw new InvalidOperationException("--kind must be users, resources, guests or all.")
        };
        var filter = new MailboxFilter { Kinds = kinds, Domain = Opt("--domain") ?? "", Contains = Opt("--contains") ?? "", EnabledOnly = Flag("--enabled-only") };
        var directory = new MailboxDirectory(config, sideName == "source" ? SessionRole.Source : SessionRole.Target, appOnly, log);
var found = (await directory.ListAsync()).Where(filter.Matches).ToList();
        foreach (var m in found) Console.WriteLine($"{m.Upn,-48} {(m.Enabled ? "enabled " : "disabled")} {m.KindText}");
        Console.WriteLine($"\n{found.Count} mailboxes.");
        if (appOnly) Console.WriteLine("Application permissions granted to this app: " + string.Join(", ", await directory.GetGrantedRolesAsync()));
        if (Opt("--map-to-domain") is { Length: > 0 } toDomain)
        {
            var outPath = Opt("--out");
            if (string.IsNullOrWhiteSpace(outPath)) { Console.WriteLine("--map-to-domain needs --out <file.csv>."); return 1; }
            MailboxMap.Save(outPath, MailboxMap.DomainSwap(found.Select(m => m.Upn), toDomain));
            Console.WriteLine($"Wrote a map of {found.Count} rows to {outPath}. Review it, fix any names that differ in the target tenant, then run copy-batch.");
        }
    }
    else if (group)
    {
        var gopts = new TreeOptions
        {
            MergeWellKnown = true, AppOnly = true, AllowNonEmpty = Flag("--allow-nonempty"), Fresh = Flag("--fresh"),
            MaxItems = int.TryParse(Opt("--max"), out var gmax) ? gmax : 100000,
        };
        var g = await new GroupCopier(config, gopts, log).RunAsync(sourceGroup, targetGroup, cts.Token);
        if (g.Failed > 0 || g.CountMismatches > 0) exitCode = 2;
    }
    else if (batch)
    {
        var rows = MailboxMap.Load(Opt("--map")!);
        var bopts = () => new TreeOptions
        {
            TargetContainer = container ?? "", MergeWellKnown = merge, AllowNonEmpty = Flag("--allow-nonempty"), Dedupe = !Flag("--no-dedupe"), IncludePim = Flag("--include-pim"), IncludeOther = Flag("--include-other"), IncludeArchive = Flag("--include-archive"), IncludeRules = Flag("--include-rules"), IncludeSettings = Flag("--include-settings"), IncludeRecoverable = Flag("--include-recoverable"), UpdateChanged = Flag("--update-changed"), ReverifyAll = Flag("--verify-all"), PimOnly = Flag("--pim-only"), ExtraPim = !Flag("--no-extra-pim"), LeaveOutPimNames = leaveOutPim, AppOnly = true,
            MaxItems = int.TryParse(Opt("--max"), out var bmax) ? bmax : 100000,
            AllowExisting = Flag("--allow-existing"), Fresh = Flag("--fresh"), IncludeRooms = false, ScanOnly = Flag("--scan"), ExcludeWellKnown = exWk, ExcludeUserFolders = exUser, ExcludeFolderNames = exNames, CreatedOnOrAfter = since, MaxItemBytes = maxBytes, Verify = !Flag("--no-verify"),
        };
        var b = await new BatchCopier(config, rows, bopts, log, parallel).RunAsync(cts.Token);
        Console.WriteLine($"results:    {BatchCopier.SaveResults(b)}");
        if (!Flag("--scan")) Console.WriteLine($"excel:      {ResultsReport.SaveExcel(b.Results, new ReportInfo(runStart, DateTime.Now - runStart, ResultsReport.DescribeSettings(bopts())))}");
        if (b.Problems > 0 || b.Failed > 0 || b.Results.Any(r => r.State == MailboxState.Skipped)) exitCode = 2;
    }
    else if (tree)
    {
        var topts = new TreeOptions
        {
            TargetContainer = container ?? "", MergeWellKnown = merge, AllowNonEmpty = Flag("--allow-nonempty"), Dedupe = !Flag("--no-dedupe"), IncludePim = Flag("--include-pim"), IncludeOther = Flag("--include-other"), IncludeArchive = Flag("--include-archive"), IncludeRules = Flag("--include-rules"), IncludeSettings = Flag("--include-settings"), IncludeRecoverable = Flag("--include-recoverable"), UpdateChanged = Flag("--update-changed"), ReverifyAll = Flag("--verify-all"), PimOnly = Flag("--pim-only"), ExtraPim = !Flag("--no-extra-pim"), LeaveOutPimNames = leaveOutPim, AppOnly = appOnly,
            MaxItems = int.TryParse(Opt("--max"), out var tmax) ? tmax : 500,
            AllowExisting = Flag("--allow-existing"), Fresh = Flag("--fresh"), IncludeRooms = Flag("--include-rooms"),
            ScanOnly = Flag("--scan"), ExcludeWellKnown = exWk, ExcludeUserFolders = exUser, ExcludeFolderNames = exNames, CreatedOnOrAfter = since, MaxItemBytes = maxBytes, Verify = !Flag("--no-verify"),
        };
        var t = await new TreeCopier(config, topts, log).RunAsync(cts.Token);
        if (!topts.ScanOnly)
        {
            var one = BatchCopier.Summarize(1, new MapRow(config.Source.Upn, config.Target.Upn), t);
            Console.WriteLine($"excel:      {ResultsReport.SaveExcel(new[] { one }, new ReportInfo(runStart, DateTime.Now - runStart, ResultsReport.DescribeSettings(topts)))}");
        }
        if (t.Failed > 0 || t.CountMismatches > 0 || (t.Verification?.Different ?? 0) > 0 || (t.Verification?.Unpaired ?? 0) > 0) exitCode = 2;
    }
    else
    {
        var options = new CopyOptions
        {
            SourceFolder = sourceFolder!, TargetFolder = targetFolder!, AppOnly = appOnly,
            MaxItems = int.TryParse(Opt("--max"), out var max) ? max : 100,
            AllowExisting = Flag("--allow-existing"), Fresh = Flag("--fresh"), Verify = !Flag("--no-verify"),
        };
        var outcome = await new FolderCopier(config, options, log).RunAsync(cts.Token);
        if (outcome.Failed > 0 || (outcome.Verification?.Different ?? 0) > 0) exitCode = 2;
    }
}
catch (Exception ex)
{
    log.Error($"STOPPED: {ex.GetType().Name}: {ex.Message}", ex);
    exitCode = 1;
}
log.Info($"\nFinished with {log.Errors} errors and {log.Warnings} warnings (exit code {exitCode}).");
log.Info($"Full log:   {log.FullLogPath}");
log.Info($"Errors:     {log.ErrorLogPath}");
if (File.Exists(log.ItemsPath)) log.Info($"Item list:  {log.ItemsPath}");
Console.WriteLine($"report:     {log.SaveReport()}");
return exitCode;
