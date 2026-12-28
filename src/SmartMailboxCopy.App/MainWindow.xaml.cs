using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Text;
using System.Text.Json;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using SmartMailboxCopy.App.Localization;

namespace SmartMailboxCopy.App;

public partial class MainWindow : Window
{
    private const int MaxLogLines = 5000;
    private static readonly string AppData = System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "SmartMailboxCopy");

    private const int StepCount = 9;
    private static string TitleOf(int step) => Loc.T($"Step{step}_Title");
    private static string DescOf(int step) => Loc.T($"Step{step}_Desc");

    // The permission names are Microsoft's and stay as they are; only the notes beside them are translated.
    private static string SourcePerms => "Mail.Read\nMailboxItem.ImportExport.All  (" + Loc.T("Conn_PermNoteExport") + ")\nMailboxItem.Read.All\nMailboxFolder.Read.All\nUser.Read.All\nMailboxSettings.Read  (" + Loc.T("Opt_IncludeRules") + ")";
    private static string TargetPerms => "Mail.ReadWrite\nMailboxItem.ImportExport.All\nMailboxItem.Read.All\nMailboxFolder.Read.All\nUser.Read.All\n"
        + "MailboxFolder.ReadWrite.All  (" + Loc.T("Opt_IncludeOther") + ")\nMailboxSettings.ReadWrite  (" + Loc.T("Opt_IncludeRules") + ")\n"
        + "Calendars.ReadWrite  (" + Loc.T("Chk_WhyCalendars") + ")\nContacts.ReadWrite  (" + Loc.T("Chk_WhyContacts") + ")";

    private AppRegistrationStore _regs = null!;
    private readonly ObservableCollection<NavItem> _nav = new();
    private readonly ObservableCollection<MailboxItem> _boxes = new();
    private readonly ICollectionView _boxView;
    private readonly ObservableCollection<MapItem> _map = new();
    private readonly ObservableCollection<RunRow> _runRows = new();
    private readonly ObservableCollection<FolderRow> _folders = new();
    /// <summary>What the Copy step shows for one mailbox: its folder rows, and the last totals and phase lines.</summary>
    private sealed class FolderSet { public readonly List<FolderRow> Rows = new(); public readonly Dictionary<string, FolderRow> ByPath = new(); public string Totals = "", Phase = ""; }
    private readonly Dictionary<int, FolderSet> _sets = new();
    private int _viewing = -1;      // 1-based number of the mailbox whose folder detail, totals and phase are on screen
    private bool _pinned;           // the person clicked a row, so the view stays on it while it is running
    private int Parallelism => Math.Clamp(ParallelBox.SelectedIndex + 1, 1, BatchCopier.MaxParallelism);
    private readonly ObservableCollection<LogLine> _log = new();
    private readonly ICollectionView _logView;
    private readonly FrameworkElement[] _panels;
    private HashSet<string> _targetAddrs = new(StringComparer.OrdinalIgnoreCase);
    private List<DirectoryMailbox> _targetBoxes = new();
    private int _step, _warnings, _errors;
    private ICollectionView _mapView = null!;
    private bool _matchSkipped;   // the Match step was skipped because every mailbox matched by itself, so Back from Options goes to Choose mailboxes
    private bool _ready, _running, _finished, _sourceOk, _targetOk, _mapStale = true;
    private CancellationTokenSource? _cts;
    private BatchCopier? _batch;
    private RunLog? _runLog;
    private string? _resultsPath, _excelPath;
    private bool _closeAfterRun;
    /// <summary>Sources of mailboxes that finished cleanly and are left out of a "retry only the ones that need a look" run.</summary>
    private HashSet<string> _skipSources = new(StringComparer.OrdinalIgnoreCase);
    private IReadOnlyList<MailboxProgress>? _lastResults;
    // A saved migration being applied: the mailboxes to tick once the source list is loaded, and the targets to fill in once the map is built.
    private HashSet<string>? _pendingSources;
    private Dictionary<string, string>? _pendingTargets;
    private string _estKey = "";
    private int _scanGen;
    private ScrollViewer? _logScroll;

    // ---- estimate and progress ----
    // Speeds measured on copies of 190 to 10,400 small messages (0 throttling): copy about 0.085 s per message, field-by-field verify about 0.065 s per
    // message, and about 20 s of fixed work per mailbox (reading the tree, locating folders, reconciling). Large attachments are slower.
    private const double SecPerMessageCopy = 0.085, SecPerMessageVerify = 0.065, SecPerMailbox = 20;
    private const double OverheadShare = 0.08;   // share of a mailbox's work before the copy starts
    private readonly Dictionary<string, (int Items, long Bytes)> _est = new(StringComparer.OrdinalIgnoreCase);
    private CancellationTokenSource? _scanCts;
    private bool _scanning;
    private string _estRange = "";
    private double[] _weights = Array.Empty<double>(), _prog = Array.Empty<double>();
    private bool[] _known = Array.Empty<bool>();
    private bool _verifyOn;
    private DateTime _runStart;
    private readonly System.Windows.Threading.DispatcherTimer _timer = new() { Interval = TimeSpan.FromSeconds(1) };
    private double CopyShare => _verifyOn ? 0.50 : 0.92;

    public MainWindow(DemoOptions? demo = null)
    {
        InitializeComponent();
        _demo = demo != null;
        _regs = _demo ? DemoData.Store() : AppRegistrationStore.Load();   // demo mode never reads or writes the real settings
        _panels = new FrameworkElement[] { Step0, SourcePanel, TargetPanel, Step3, Step4, Step5, Step6, Step7, Step8 };
        for (var i = 0; i < StepCount; i++) _nav.Add(new NavItem { Label = Loc.T($"Step{i}_Label"), Number = i + 1, IsLast = i == StepCount - 1 });
        StepBar.ItemsSource = _nav;

        _boxView = CollectionViewSource.GetDefaultView(_boxes);
        _boxView.Filter = PassesFilter;
        MailboxGrid.ItemsSource = _boxView;
        _mapView = CollectionViewSource.GetDefaultView(_map);
        _mapView.Filter = o => ShowAllRows.IsChecked == true || (o is MapItem mi && !mi.Ready);   // only the rows that still need a decision, unless "show all" is ticked
        MapGrid.ItemsSource = _mapView;
        RunGrid.ItemsSource = _runRows;
        FolderGrid.ItemsSource = _folders;
        _logView = CollectionViewSource.GetDefaultView(_log);
        _logView.Filter = o => o is LogLine l && l.Level >= LogLevel.Info && (OnlyProblems.IsChecked != true || l.Level >= LogLevel.Warn);
        LogList.ItemsSource = _logView;

        SourcePanel.Setup(Loc.T("Conn_SourceIntro"), Loc.T("Conn_SourcePermsIntro"), SourcePerms);
        TargetPanel.Setup(Loc.T("Conn_TargetIntro"), Loc.T("Conn_TargetPermsIntro"), TargetPerms);
        SourcePanel.ManageRequested += ManageRegs; TargetPanel.ManageRequested += ManageRegs;
        SourcePanel.TestRequested += async () => await ConnectAsync(SourcePanel, SessionRole.Source);
        TargetPanel.TestRequested += async () => await ConnectAsync(TargetPanel, SessionRole.Target);
        SourcePanel.SelectionChangedByUser += () => { _sourceOk = false; _boxes.Clear(); _map.Clear(); _mapStale = true; RememberRegistrations(); UpdateNav(); };
        TargetPanel.SelectionChangedByUser += () => { _targetOk = false; _targetBoxes = new(); _targetAddrs.Clear(); _mapStale = true; RememberRegistrations(); UpdateNav(); };

        if (!_demo) ImportLegacyConfig();
        RefreshRegistrations(null, null);
        Protected.Text = string.Join(Environment.NewLine, _regs.ProtectedMailboxes);
        LeaveOutCal.Text = string.Join(Environment.NewLine, _regs.LeaveOutCalendars);
        ContainerName.Text = _regs.LastContainer != "" ? _regs.LastContainer : Loc.T("Opt_DefaultFolderName");
        _ready = true;
        GoTo(0);
        if (demo != null) ApplyDemo(demo);
    }

    // =============================== registrations ===============================

    private void ManageRegs_Click(object s, RoutedEventArgs e) => ManageRegs();

    private void ManageRegs()
    {
        var keepS = SourcePanel.Selected; var keepT = TargetPanel.Selected;
        if (new RegistrationsDialog(_regs) { Owner = this }.ShowDialog() != true) _regs = AppRegistrationStore.Load();   // cancelled: drop in-memory edits
        RefreshRegistrations(keepS, keepT);
    }

    private void RefreshRegistrations(AppRegistration? keepS, AppRegistration? keepT)
    {
        // a registration object may have been replaced by a reload: find the same one by tenant and client ID
        AppRegistration? Same(AppRegistration? r) => r == null ? null : _regs.Find(r.TenantId, r.ClientId);
        // nothing kept: the ones used last time, otherwise the first for the source and the second for the target
        SourcePanel.SetRegistrations(_regs.Registrations, Same(keepS) ?? (keepS == null ? _regs.FindByKey(_regs.LastSource) ?? (_regs.Registrations.Count > 0 ? _regs.Registrations[0] : null) : null));
        TargetPanel.SetRegistrations(_regs.Registrations, Same(keepT) ?? (keepT == null ? _regs.FindByKey(_regs.LastTarget) ?? (_regs.Registrations.Count > 1 ? _regs.Registrations[1] : _regs.Registrations.Count > 0 ? _regs.Registrations[0] : null) : null));
        _sourceOk = _targetOk = false; UpdateNav();
    }

    /// <summary>Saves which registrations were chosen, so the next start opens with the same ones.</summary>
    private void RememberRegistrations()
    {
        if (_demo) return;
        _regs.LastSource = AppRegistrationStore.KeyOf(SourcePanel.Selected); _regs.LastTarget = AppRegistrationStore.KeyOf(TargetPanel.Selected);
        try { _regs.Save(); } catch { }
    }

    /// <summary>First run: bring over the tenant, app and secret already in an old config file so nothing has to be retyped.</summary>
    private void ImportLegacyConfig()
    {
        if (_regs.Registrations.Count > 0) return;
        var path = CopyConfig.Find(Directory.GetCurrentDirectory()) ?? CopyConfig.Find(AppContext.BaseDirectory);
        if (path == null) return;
        try
        {
            var root = JsonDocument.Parse(File.ReadAllText(path)).RootElement;
            string C(string n) { var v = root.TryGetProperty(n, out var x) && x.ValueKind == JsonValueKind.String ? x.GetString() ?? "" : ""; return v.StartsWith('<') ? "" : v; }
            void Add(string name, string side)
            {
                if (!Guid.TryParse(C(side + "Tenant"), out _) || !Guid.TryParse(C(side + "ClientId"), out _) || _regs.Find(C(side + "Tenant"), C(side + "ClientId")) != null) return;
                var r = new AppRegistration { Name = name, TenantId = C(side + "Tenant"), ClientId = C(side + "ClientId") };
                if (C(side + "ClientSecret") != "") r.SetClientSecret(C(side + "ClientSecret"));
                _regs.Registrations.Add(r);
            }
            Add("Source tenant app", "source"); Add("Target tenant app", "target");
            if (root.TryGetProperty("protectedMailboxes", out var pm) && pm.ValueKind == JsonValueKind.Array)
                _regs.ProtectedMailboxes = pm.EnumerateArray().Select(x => x.GetString() ?? "").Where(x => x != "" && !x.StartsWith('<')).ToList();
            if (_regs.Registrations.Count > 0) _regs.Save();
        }
        catch { }
    }

    internal static string Friendly(string msg)
    {
        if (msg.Contains("7000215")) return Loc.T("Err_SecretInvalid");
        if (msg.Contains("7000222")) return Loc.T("Err_SecretExpired");
        if (msg.Contains("700016")) return Loc.T("Err_ClientNotFound");
        if (msg.Contains("90002") || msg.Contains("90013")) return Loc.T("Err_TenantNotFound");
        // the HTTP status as the engine writes it, "(403)", not any "403" that happens to sit inside an ID or a trace number
        if (msg.Contains("(403)") || msg.Contains("Authorization_RequestDenied")) return Loc.T("Err_MissingUserRead");
        return msg.Length > 260 ? msg[..260] + "…" : msg;
    }

    /// <summary>Compares the application permissions the app was granted with what this role needs. Optional ones only matter for additional calendars and contact folders.</summary>
    internal static (string Text, bool AllRequiredOk) CheckRoles(SessionRole role, IReadOnlyList<string> granted)
    {
        bool Has(string name) => granted.Contains(name, StringComparer.OrdinalIgnoreCase);
        var rows = new List<(string Label, bool Ok, bool Required, string Why)>();
        if (role == SessionRole.Source) rows.Add(("Mail.Read", Has("Mail.Read") || Has("Mail.ReadWrite"), true, Loc.T("Chk_WhyReadMail")));
        else rows.Add(("Mail.ReadWrite", Has("Mail.ReadWrite"), true, Loc.T("Chk_WhyCreateFolders")));
        // reading items and moving them are separate permissions; ImportExport.All covers both reading and export
        var moves = Has("MailboxItem.ImportExport.All");
        if (role == SessionRole.Source) rows.Add(("MailboxItem.Export.All", moves || Has("MailboxItem.Export.All"), true, Loc.T("Chk_WhyImportExport")));
        else rows.Add(("MailboxItem.ImportExport.All", moves, true, Loc.T("Chk_WhyImportExport")));
        rows.Add(("MailboxItem.Read.All", moves || Has("MailboxItem.Read.All"), true, Loc.T("Chk_WhyImportExport")));
        rows.Add(("MailboxFolder.Read.All", Has("MailboxFolder.Read.All") || Has("MailboxFolder.ReadWrite.All"), true, Loc.T("Chk_WhyFolderTree")));
        rows.Add(("User.Read.All", Has("User.Read.All"), true, Loc.T("Chk_WhyListMailboxes")));
        if (role == SessionRole.Target)
        {
            rows.Add(("Calendars.ReadWrite", Has("Calendars.ReadWrite"), false, Loc.T("Chk_WhyCalendars")));
            rows.Add(("Contacts.ReadWrite", Has("Contacts.ReadWrite"), false, Loc.T("Chk_WhyContacts")));
            rows.Add(("MailboxFolder.ReadWrite.All", Has("MailboxFolder.ReadWrite.All"), false, Loc.T("Chk_WhyTasksArchive")));
            rows.Add(("MailboxSettings.ReadWrite", Has("MailboxSettings.ReadWrite"), false, Loc.T("Chk_WhyRulesSettings")));
        }
        else rows.Add(("MailboxSettings.Read", Has("MailboxSettings.Read") || Has("MailboxSettings.ReadWrite"), false, Loc.T("Chk_WhyRulesSettings")));
        var sb = new StringBuilder(Loc.T("Chk_Header") + "\n");
        foreach (var r in rows) sb.AppendLine(r.Ok ? $"  ✓ {r.Label}" : r.Required ? "  ✗ " + Loc.T("Chk_Missing", r.Label, r.Why) : "  – " + Loc.T("Chk_NotGranted", r.Label, r.Why));
        if (rows.Any(r => !r.Ok && r.Required)) sb.Append(Loc.T("Chk_AddMissing") + "\n" + Loc.T("Chk_ScopedNote"));
        return (sb.ToString().TrimEnd(), rows.All(r => r.Ok || !r.Required));
    }

    private async Task ConnectAsync(ConnectionPanel panel, SessionRole role)
    {
        var reg = panel.Selected;
        if (reg == null) { panel.SetResult(Loc.T("Conn_ChooseReg"), false); return; }
        var secret = reg.GetClientSecret();
        if (secret == null) { panel.SetResult(Loc.T("Conn_NoSecret"), false); return; }
        panel.SetBusy(true); panel.SetResult(Loc.T("Conn_Connecting"), null);
        var ok = false;
        try
        {
            var side = new SideConfig(reg.TenantId, reg.ClientId, "", reg.ClientId, secret);
            var log = new RunLog(); log.Hide(secret);
            var dir = new MailboxDirectory(new CopyConfig(side, side), role, true, log);
            var list = await Task.Run(() => dir.ListAsync());
            var granted = await Task.Run(() => dir.GetGrantedRolesAsync());
            var (checkText, checkOk) = CheckRoles(role, granted);
            panel.SetChecks(checkText, checkOk);
            if (role == SessionRole.Source) LoadSourceBoxes(list);
            else { _targetBoxes = list; _targetAddrs = list.SelectMany(m => new[] { m.Upn, m.Mail }).ToHashSet(StringComparer.OrdinalIgnoreCase); }
            _mapStale = true; ok = true;
            panel.SetResult(Loc.T("Conn_Connected", list.Count), true);
        }
        catch (Exception ex) { panel.SetResult(Friendly(ex.Message), false); }
        finally
        {
            if (role == SessionRole.Source) _sourceOk = ok; else _targetOk = ok;
            panel.SetBusy(false); UpdateNav();
        }
    }

    // =============================== choose mailboxes ===============================

    private void LoadSourceBoxes(List<DirectoryMailbox> list)
    {
        _boxes.Clear(); _map.Clear();
        foreach (var d in list)
        {
            var m = new MailboxItem { Name = d.DisplayName, Upn = d.Upn, Mail = d.Mail, Kind = d.Kind, Enabled = d.Enabled };
            m.PropertyChanged += (_, _) => { _mapStale = true; if (!_bulk) { UpdateSelectionText(); UpdateNav(); } };
            _boxes.Add(m);
        }
        var domains = list.Select(d => d.Domain).Where(x => x != "").Distinct(StringComparer.OrdinalIgnoreCase).OrderBy(x => x).ToList();
        DomainFilter.ItemsSource = new[] { Loc.T("Boxes_AllDomains") }.Concat(domains).ToList();
        DomainFilter.SelectedIndex = 0;
        if (_pendingSources != null)   // a saved migration: tick the mailboxes it named
        {
            var found = 0;
            InBulk(() => { foreach (var b in _boxes) if (_pendingSources.Contains(b.Upn)) { b.Selected = true; found++; } });
            var missing = _pendingSources.Count - found; _pendingSources = null;
            if (missing > 0) ThemedMessage.Show(this, Loc.T("Mig_NotMatched", missing), Loc.T("App_Name"), warning: true);
        }
        _boxView.Refresh(); UpdateSelectionText();
    }

    /// <summary>Ticks (or, when they are all ticked already, unticks) the rows highlighted in the grid.</summary>
    private void TickHighlighted_Click(object s, RoutedEventArgs e)
    {
        var rows = MailboxGrid.SelectedItems.OfType<MailboxItem>().ToList();
        var to = !rows.All(r => r.Selected);
        InBulk(() => { foreach (var r in rows) r.Selected = to; });
    }

    /// <summary>Space ticks or unticks every highlighted row at once (a focused check box handles its own Space).</summary>
    private void MailboxGrid_KeyDown(object s, System.Windows.Input.KeyEventArgs e)
    {
        if (e.Key != System.Windows.Input.Key.Space || e.OriginalSource is CheckBox or TextBox) return;
        TickHighlighted_Click(s, e);
        e.Handled = true;
    }

    private bool PassesFilter(object o)
    {
        if (o is not MailboxItem m) return false;
        if (!(m.Kind == MailboxKind.User && KindUsers.IsChecked == true || m.Kind == MailboxKind.UnlicensedResource && KindResources.IsChecked == true || m.Kind == MailboxKind.Guest && KindGuests.IsChecked == true)) return false;
        if (EnabledOnly.IsChecked == true && !m.Enabled) return false;
        if (DomainFilter.SelectedIndex > 0 && !string.Equals(m.Domain, DomainFilter.SelectedItem as string, StringComparison.OrdinalIgnoreCase)) return false;
        var q = SearchBox.Text.Trim();
        return q == "" || m.Upn.Contains(q, StringComparison.OrdinalIgnoreCase) || m.Name.Contains(q, StringComparison.OrdinalIgnoreCase);
    }

    private void Filter_Changed(object s, RoutedEventArgs e) { if (_ready) { _boxView.Refresh(); UpdateSelectionText(); } }
    private void Search_Changed(object s, TextChangedEventArgs e) { if (_ready) { _boxView.Refresh(); UpdateSelectionText(); } }
    private IEnumerable<MailboxItem> Shown() => _boxView.Cast<MailboxItem>();
    private void SelectShown_Click(object s, RoutedEventArgs e) => InBulk(() => { foreach (var m in Shown().ToList()) m.Selected = true; });
    private void UnselectShown_Click(object s, RoutedEventArgs e) => InBulk(() => { foreach (var m in Shown().ToList()) m.Selected = false; });

    private bool _bulk;
    /// <summary>Changes many rows and recalculates once afterwards: with thousands of mailboxes, once per row would freeze the window.</summary>
    private void InBulk(Action change)
    {
        var outer = !_bulk;
        _bulk = true;
        try { change(); }
        finally
        {
            if (outer)
            {
                _bulk = false;
                if (_map.Count > 0) RecheckAll();
                UpdateSelectionText(); UpdateNav();
            }
        }
    }
    private async void RefreshSource_Click(object s, RoutedEventArgs e) => await ConnectAsync(SourcePanel, SessionRole.Source);

    private void UpdateSelectionText()
    {
        var sel = _boxes.Count(m => m.Selected); var shown = Shown().Count(); var hidden = _boxes.Count(m => m.Selected && !PassesFilter(m));
        SelectionText.Text = Loc.T("Boxes_Selection", sel, shown, _boxes.Count) + (hidden > 0 ? Loc.T("Boxes_SelectionHidden", hidden) : "");
    }

    // =============================== match mailboxes ===============================

    private void BuildMap()
    {
        var existing = _map.ToDictionary(m => m.Source, StringComparer.OrdinalIgnoreCase);
        var domains = _targetBoxes.Select(m => m.Domain).Where(d => d != "").ToList();
        TargetDomain.ItemsSource = domains.Distinct(StringComparer.OrdinalIgnoreCase).OrderBy(d => d).ToList();
        if (TargetDomain.Text.Trim() == "")
            TargetDomain.Text = domains.GroupBy(d => d, StringComparer.OrdinalIgnoreCase).OrderByDescending(g => g.Count()).Select(g => g.Key).FirstOrDefault() ?? "";
        _map.Clear();
        foreach (var m in _boxes.Where(b => b.Selected))
        {
            if (existing.TryGetValue(m.Upn, out var old)) { _map.Add(old); continue; }
            var item = new MapItem { Source = m.Upn, Target = Suggest(m.Upn) };
            item.PropertyChanged += (_, a) => { if (a.PropertyName == nameof(MapItem.Target) && !_bulk) { RecheckAll(); UpdateNav(); } };
            _map.Add(item);
        }
        if (_pendingTargets != null)   // a saved migration: put back the matches it holds
        {
            InBulk(() => { foreach (var m in _map) if (_pendingTargets.TryGetValue(m.Source, out var saved) && saved != "") m.Target = saved; });
            _pendingTargets = null;
        }
        RecheckAll(); _mapStale = false;
    }

    /// <summary>
    /// The address the engine must use for a typed target. The Match step accepts either the sign-in name (UPN) or the mail address, but the engine
    /// checks the signed-in account against the UPN, so a mail address that differs from it is turned into the UPN here.
    /// </summary>
    private string TargetUpn(string typed)
    {
        var t = typed.Trim();
        return _targetBoxes.FirstOrDefault(b => string.Equals(b.Upn, t, StringComparison.OrdinalIgnoreCase) || string.Equals(b.Mail, t, StringComparison.OrdinalIgnoreCase))?.Upn ?? t;
    }

    /// <summary>The mailboxes that will be copied: matched and ready, minus any a "retry only the ones that need a look" run leaves out.</summary>
    private List<MapItem> ReadyRows() => _map.Where(m => m.Ready && !_skipSources.Contains(m.Source)).ToList();

    private string Suggest(string source) => TargetDomain.Text.Trim() == "" ? "" : MailboxMap.DomainSwap(new[] { source }, TargetDomain.Text.Trim())[0].Target;

    private void RecheckAll()
    {
        var dupes = _map.GroupBy(m => m.Target.Trim(), StringComparer.OrdinalIgnoreCase).Where(g => g.Key != "" && g.Count() > 1).Select(g => g.Key).ToHashSet(StringComparer.OrdinalIgnoreCase);
        foreach (var m in _map)
        {
            var t = m.Target.Trim();
            var isReady = t != "" && t.Contains('@') && !dupes.Contains(t) && _targetAddrs.Contains(t);
            m.Status = t == "" ? Loc.T("Match_Enter") : !t.Contains('@') ? Loc.T("Match_NotEmail") : dupes.Contains(t) ? Loc.T("Match_Dupe")
                : isReady ? Loc.T("Match_Ready") : Loc.T("Match_NotFound");
            m.Ready = isReady;
        }
        var readyCount = _map.Count(m => m.Ready);
        MapSummary.Text = Loc.T("Match_Summary", readyCount, _map.Count) + (readyCount < _map.Count ? Loc.T("Match_SummaryLeft", _map.Count - readyCount) : "");
    }

    private void ApplyDomain_Click(object s, RoutedEventArgs e) { InBulk(() => { foreach (var m in _map) m.Target = Suggest(m.Source); }); RefreshMapView(); }

    private void ShowAllRows_Changed(object s, RoutedEventArgs e) { if (_mapView != null) RefreshMapView(); }

    /// <summary>Re-applies the "only rows that need a decision" filter and says how many matched rows are hidden. Not called while typing, so a row you just fixed stays in view until you leave.</summary>
    private void RefreshMapView()
    {
        _mapView.Refresh();
        var hidden = ShowAllRows.IsChecked == true ? 0 : _map.Count(m => m.Ready);
        MapHidden.Text = hidden > 0 ? Loc.T("Match_HiddenMatched", hidden) : "";
    }

    /// <summary>True when every selected mailbox already found its target, so the Match step has nothing to decide.</summary>
    private bool AllMatched() { if (_mapStale) BuildMap(); return _map.Count > 0 && _map.All(m => m.Ready); }

    private void ImportMap_Click(object s, RoutedEventArgs e)
    {
        var dlg = new Microsoft.Win32.OpenFileDialog { Filter = Loc.T("Match_CsvFilter"), Title = Loc.T("Match_ImportTitle") };
        if (dlg.ShowDialog(this) != true) return;
        try
        {
            var rows = MailboxMap.Load(dlg.FileName); var matched = 0;
            var bySource = _map.ToDictionary(m => m.Source, StringComparer.OrdinalIgnoreCase);
            InBulk(() => { foreach (var r in rows) if (bySource.TryGetValue(r.Source, out var m)) { m.Target = r.Target; matched++; } });
            RefreshMapView();
            ThemedMessage.Show(this, Loc.T("Match_Imported", matched, rows.Count), Loc.T("Match_ImportedTitle"));
        }
        catch (Exception ex) { ThemedMessage.Show(this, ex.Message, Loc.T("Match_ReadFail"), warning: true); }
    }

    private void ExportMap_Click(object s, RoutedEventArgs e)
    {
        var dlg = new Microsoft.Win32.SaveFileDialog { Filter = Loc.T("Match_ExportFilter"), FileName = "mailbox-map.csv", Title = Loc.T("Match_ExportTitle") };
        if (dlg.ShowDialog(this) == true) MailboxMap.Save(dlg.FileName, _map.Select(m => new MapRow(m.Source, m.Target)));
    }

    // =============================== options and review ===============================

    private bool PimOnlyOn => PimOnly.IsChecked == true;
    private bool Merge => PimOnlyOn || ModeMerge.IsChecked == true;
    private bool WantsPim => Merge && (PimOnlyOn || IncludePim.IsChecked == true);
    private bool WantsOther => !PimOnlyOn && Merge && IncludeOther.IsChecked == true;
    private bool WantsArchive => !PimOnlyOn && IncludeArchive.IsChecked == true;
    private bool WantsRules => !PimOnlyOn && IncludeRules.IsChecked == true;
    private bool WantsSettings => !PimOnlyOn && IncludeSettings.IsChecked == true;
    private bool WantsRecoverable => !PimOnlyOn && IncludeRecoverable.IsChecked == true;
    private bool WantsUpdate => UpdateChanged.IsChecked == true;
    private bool WantsReverify => ReverifyAll.IsChecked == true;
    private HashSet<string> LeaveOutSet() => LeaveOutCal.Text.Split('\n', '\r').Select(x => x.Trim()).Where(x => x != "").ToHashSet(StringComparer.OrdinalIgnoreCase);
    private List<string> LeaveOutList() => LeaveOutSet().ToList();
    private List<string> ProtectedList() => Protected.Text.Split('\n', '\r', ';', ',').Select(x => x.Trim()).Where(x => x != "").Distinct(StringComparer.OrdinalIgnoreCase).ToList();

    private void Mode_Changed(object s, RoutedEventArgs e)
    {
        if (!_ready) return;
        MailSection.Visibility = PimOnlyOn ? Visibility.Collapsed : Visibility.Visible;
        ContainerName.IsEnabled = !Merge;
        IncludePim.IsEnabled = ModeMerge.IsChecked == true && !PimOnlyOn;
        IncludeOther.IsEnabled = ModeMerge.IsChecked == true && !PimOnlyOn;
        AllowNonEmpty.IsEnabled = Merge;
        Dedupe.IsEnabled = !PimOnlyOn; Verify.IsEnabled = !PimOnlyOn;
        UpdateFilterHeader();
        UpdateNav();
    }

    private void UpdateFilterHeader()
    {
        var n = 0;
        n += new[] { FolderInbox, FolderSent, FolderDrafts, FolderDeleted, FolderJunk, FolderArchive, FolderUser }.Count(c => c.IsChecked == true) > 0 ? 1 : 0;
        n += DateFilter.IsChecked == true ? 1 : 0; n += SizeFilter.IsChecked == true ? 1 : 0;
        FilterExpander.Header = n == 0 ? Loc.T("Opt_LimitNone") : Loc.T("Opt_LimitSome", n);
    }

    private void Option_Changed(object s, RoutedEventArgs e)
    {
        if (!_ready) return;
        SinceDate.IsEnabled = DateFilter.IsChecked == true; MaxMb.IsEnabled = SizeFilter.IsChecked == true;
        if (DateFilter.IsChecked == true && SinceDate.SelectedDate == null) SinceDate.SelectedDate = DateTime.Today.AddYears(-1);
        UpdateFilterHeader();
        UpdateNav();
    }
    private void DateChanged(object s, SelectionChangedEventArgs e) { if (_ready) { UpdateFilterHeader(); UpdateNav(); } }

    private sealed record Filters(HashSet<string> Exclude, bool ExcludeUser, DateTime? Since, long MaxBytes);

    private Filters ReadFilters()
    {
        var ex = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        void Add(CheckBox box, string wk) { if (box.IsChecked == true) ex.Add(wk); }
        Add(FolderInbox, "inbox"); Add(FolderSent, "sentitems"); Add(FolderDrafts, "drafts"); Add(FolderDeleted, "deleteditems"); Add(FolderJunk, "junkemail"); Add(FolderArchive, "archive");
        DateTime? since = DateFilter.IsChecked == true && SinceDate.SelectedDate is { } d ? DateTime.SpecifyKind(d.Date, DateTimeKind.Local).ToUniversalTime() : null;
        var bytes = SizeFilter.IsChecked == true && long.TryParse(MaxMb.Text.Trim(), out var mb) && mb > 0 ? mb * 1048576 : 0;
        return new Filters(ex, FolderUser.IsChecked == true, since, bytes);
    }

    private bool FiltersValid() =>
        (DateFilter.IsChecked != true || SinceDate.SelectedDate != null)
        && (SizeFilter.IsChecked != true || (long.TryParse(MaxMb.Text.Trim(), out var mb) && mb > 0))
        && (PimOnlyOn || new[] { FolderInbox, FolderSent, FolderDrafts, FolderDeleted, FolderJunk, FolderArchive, FolderUser }.Any(c => c.IsChecked != true));
    private void Option_Changed(object s, TextChangedEventArgs e) { if (_ready) UpdateNav(); }

    private static string FolderName(string wellKnown) => wellKnown switch
    {
        "inbox" => Loc.T("Folder_Inbox"), "sentitems" => Loc.T("Folder_Sent"), "drafts" => Loc.T("Folder_Drafts"), "deleteditems" => Loc.T("Folder_Deleted"),
        "junkemail" => Loc.T("Folder_Junk"), "archive" => Loc.T("Folder_Archive"), _ => wellKnown
    };

    private void BuildReview()
    {
        var ready = ReadyRows(); var left = _map.Count(m => !m.Ready);
        var sb = new StringBuilder();
        sb.AppendLine(Loc.T("Rev_Copy", ready.Count, SourcePanel.Selected?.DisplayName, TargetPanel.Selected?.DisplayName));
        if (_skipSources.Count > 0) sb.AppendLine(Loc.T("Rev_Retry", ready.Count));
        if (PimOnlyOn) sb.AppendLine(Loc.T("Rev_PimOnly"));
        else sb.AppendLine(Merge ? Loc.T("Rev_Merge") : Loc.T("Rev_Container", ContainerName.Text.Trim()));
        if (WantsPim && LeaveOutSet().Count > 0) sb.AppendLine(Loc.T("Rev_LeftOutCal", LeaveOutSet().Count));
        if (!PimOnlyOn) sb.AppendLine(Loc.T(WantsPim ? "Rev_PimYes" : "Rev_PimNo"));
        if (!PimOnlyOn) sb.AppendLine(Loc.T(Dedupe.IsChecked == true ? "Rev_DedupeOn" : "Rev_DedupeOff"));
        if (!PimOnlyOn)
        {
            var f = ReadFilters(); var omitted = new List<string>();
            foreach (var (box, name) in new[] { (FolderInbox, "inbox"), (FolderSent, "sentitems"), (FolderDrafts, "drafts"), (FolderDeleted, "deleteditems"), (FolderJunk, "junkemail"), (FolderArchive, "archive") })
                if (box.IsChecked == true) omitted.Add(FolderName(name));
            if (FolderUser.IsChecked == true) omitted.Add(Loc.T("Folder_User"));
            if (omitted.Count > 0) sb.AppendLine(Loc.T("Rev_LeftOut", string.Join(", ", omitted)));
            if (f.Since != null && SinceDate.SelectedDate is { } sd) sb.AppendLine(Loc.T("Rev_Since", sd.ToString("yyyy-MM-dd", System.Globalization.CultureInfo.InvariantCulture)));
            if (f.MaxBytes > 0) sb.AppendLine(Loc.T("Rev_MaxSize", f.MaxBytes / 1048576));
        }
        if (!PimOnlyOn) sb.AppendLine(Loc.T(Verify.IsChecked == true ? "Rev_VerifyOn" : "Rev_VerifyOff"));
        var also = new List<string>();
        if (WantsOther) also.Add(Loc.T("Opt_IncludeOther"));
        if (WantsArchive) also.Add(Loc.T("Opt_IncludeArchive"));
        if (WantsRules) also.Add(Loc.T("Opt_IncludeRules"));
        if (WantsSettings) also.Add(Loc.T("Opt_IncludeSettings"));
        if (WantsRecoverable) also.Add(Loc.T("Opt_IncludeRecoverable"));
        if (WantsUpdate) also.Add(Loc.T("Opt_UpdateChanged"));
        if (also.Count > 0) sb.AppendLine(Loc.T("Rev_Also", string.Join("; ", also)));
        sb.Append(Parallelism > 1 ? Loc.T("Rev_Parallel", Parallelism) : Loc.T("Rev_Sequential"));
        PlanText.Text = sb.ToString();

        var warn = new List<string>();
        if (left > 0) warn.Add(Loc.T("Rev_WarnLeft", left));
        var resources = ready.Count(r => _boxes.FirstOrDefault(b => string.Equals(b.Upn, r.Source, StringComparison.OrdinalIgnoreCase))?.Kind == MailboxKind.UnlicensedResource);
        if (resources > 0) warn.Add(Loc.T("Rev_WarnResource", resources));
        if (Merge) warn.Add(Loc.T(PimOnlyOn ? "Rev_WarnMergePim" : "Rev_WarnMerge"));
        WarnCard.Visibility = warn.Count > 0 ? Visibility.Visible : Visibility.Collapsed;
        WarnText.Text = string.Join("\n\n", warn.Select(w => "• " + w));
        Understand.Visibility = Merge ? Visibility.Visible : Visibility.Collapsed; Understand.IsChecked = false;
    }

    // =============================== wizard navigation ===============================

    private bool CanNext() => _step switch
    {
        1 => _sourceOk && SourcePanel.Selected != null,
        2 => _targetOk && TargetPanel.Selected != null,
        3 => _boxes.Any(b => b.Selected),
        4 => _map.Any(m => m.Ready),
        5 => (Merge || ContainerName.Text.Trim() != "") && FiltersValid(),
        6 => !Merge || Understand.IsChecked == true,   // an estimate still running does not block Start: Start cancels it
        7 => _finished,
        _ => true,
    };

    private string NextHint() => _step switch
    {
        1 => _sourceOk ? "" : Loc.T("Hint_Source"),
        2 => _targetOk ? "" : Loc.T("Hint_Target"),
        3 => _boxes.Any(b => b.Selected) ? "" : Loc.T("Hint_TickOne"),
        4 => _map.Any(m => m.Ready) ? "" : Loc.T("Hint_OneReady"),
        5 => !Merge && ContainerName.Text.Trim() == "" ? Loc.T("Hint_EnterFolder") : !FiltersValid() ? Loc.T("Hint_Filters") : "",
        6 => !Merge || Understand.IsChecked == true ? "" : Loc.T("Hint_Understand"),
        _ => "",
    };

    private void UpdateNav()
    {
        if (!_ready) return;
        BackButton.Visibility = _step > 0 && _step < 7 && !_running ? Visibility.Visible : Visibility.Collapsed;
        NextButton.Visibility = _running ? Visibility.Collapsed : Visibility.Visible;
        StopButton.Visibility = _running ? Visibility.Visible : Visibility.Collapsed;
        NextButton.Content = Loc.T(_step switch { 0 => "Btn_GetStarted", 6 => "Btn_Start", 7 => "Btn_ViewResults", 8 => "Btn_NewMigration", _ => "Btn_Next" });
        RunAgainButton.Visibility = _step == 8 ? Visibility.Visible : Visibility.Collapsed;
        NextButton.IsEnabled = CanNext();
        RegsButton.IsEnabled = SettingsButton.IsEnabled = !_running;   // changing registrations or settings mid-copy would pull the ground from under it
        RetryProblemsButton.Visibility = _step == 8 && _lastResults != null && _lastResults.Any(r => r.State != MailboxState.Done) ? Visibility.Visible : Visibility.Collapsed;
        NavHint.Text = NextHint();
        foreach (var n in _nav) n.Done = n.Number - 1 < _step;
    }

    private void GoTo(int step)
    {
        if (_scanning && step != 6) _scanCts?.Cancel();
        _step = step;
        for (var i = 0; i < _panels.Length; i++) _panels[i].Visibility = i == step ? Visibility.Visible : Visibility.Collapsed;
        StepTitle.Text = TitleOf(step); StepDesc.Text = DescOf(step);
        for (var i = 0; i < _nav.Count; i++) _nav[i].Current = i == step;
        if (_panels[step] is ScrollViewer sv) Dispatcher.BeginInvoke(() => sv.ScrollToTop(), System.Windows.Threading.DispatcherPriority.Loaded);   // always open a screen at its top
        if (step == 3) UpdateSelectionText();
        if (step == 4 && _mapStale) BuildMap();
        if (step == 4) { _matchSkipped = false; ShowAllRows.IsChecked = !_map.Any(m => !m.Ready); RefreshMapView(); }
        if (step == 5) Mode_Changed(this, null!);
        if (step == 6) { SaveSettings(); BuildReview(); if (!_demo) _ = EstimateAsync(); }
        UpdateNav();
    }

    private void SaveSettings()
    {
        if (_demo) return;
        _regs.ProtectedMailboxes = ProtectedList();
        _regs.LeaveOutCalendars = LeaveOutList();
        if (ContainerName.Text.Trim() != "") _regs.LastContainer = ContainerName.Text.Trim();
        try { _regs.Save(); } catch { }
    }

    /// <summary>A finished step in the step bar takes you back to it (never while a copy is running).</summary>
    private void Step_Click(object s, RoutedEventArgs e)
    {
        if (_running || s is not FrameworkElement { DataContext: NavItem n }) return;
        if (n.Number - 1 < _step) GoTo(n.Number - 1);
    }

    private void Minimize_Click(object s, RoutedEventArgs e) => WindowState = WindowState.Minimized;
    private void MaximizeRestore_Click(object s, RoutedEventArgs e) => WindowState = WindowState == WindowState.Maximized ? WindowState.Normal : WindowState.Maximized;
    private void CloseWindow_Click(object s, RoutedEventArgs e) => Close();

    private void Settings_Click(object s, RoutedEventArgs e)
    {
        if (_demo) return;   // demo mode never writes the saved settings
        new SettingsDialog(_regs) { Owner = this }.ShowDialog();
    }

    private void Back_Click(object s, RoutedEventArgs e) { if (_step > 0 && !_running) GoTo(_step == 5 && _matchSkipped ? 3 : _step - 1); }

    private async void Next_Click(object s, RoutedEventArgs e)
    {
        if (!CanNext()) return;
        if (_step == 6) await StartRunAsync();
        else if (_step == 7) GoTo(8);
        else if (_step == 8) NewMigration();
        else if (_step == 3 && AllMatched()) { GoTo(5); _matchSkipped = true; }   // nothing to match by hand: skip the Match step
        else GoTo(_step + 1);
    }

    // =============================== the run ===============================

    private bool _starting;

    /// <summary>A second click on Start (while the estimate is still stopping) must not start a second run.</summary>
    private async Task StartRunAsync()
    {
        if (_starting || _running) return;
        _starting = true;
        try { await RunCopyAsync(); }
        finally { _starting = false; }
    }

    private async Task RunCopyAsync()
    {
        var ready = ReadyRows();
        var sReg = SourcePanel.Selected!; var tReg = TargetPanel.Selected!;
        var sSecret = sReg.GetClientSecret(); var tSecret = tReg.GetClientSecret();
        if (sSecret == null || tSecret == null) { ThemedMessage.Show(this, Loc.T("Run_NoSecret"), Loc.T("Run_CannotStart"), warning: true); return; }
        var prot = ProtectedList();
        var cfg = new CopyConfig(new SideConfig(sReg.TenantId, sReg.ClientId, "", sReg.ClientId, sSecret), new SideConfig(tReg.TenantId, tReg.ClientId, "", tReg.ClientId, tSecret), prot);
        var rows = ready.Select(m => new MapRow(m.Source.Trim(), TargetUpn(m.Target))).ToList();
        var problems = MailboxMap.Validate(rows, cfg.IsProtected);
        if (problems.Count > 0) { ThemedMessage.Show(this, Loc.T("Run_FixFirst") + "\n\n" + string.Join("\n", problems), Loc.T("Run_CannotStart"), warning: true); return; }

        var merge = Merge; var container = ContainerName.Text.Trim(); var pim = WantsPim; var pimOnly = PimOnlyOn; var nonEmpty = merge && AllowNonEmpty.IsChecked == true;
        var mailboxSettings = WantsSettings; var recoverable = WantsRecoverable; var update = WantsUpdate; var reverify = WantsReverify;
        var other = WantsOther; var archive = WantsArchive; var mailRules = WantsRules; var dedupe = Dedupe.IsChecked == true; var verify = Verify.IsChecked == true; var fresh = Fresh.IsChecked == true; var flt = ReadFilters(); var leaveOut = LeaveOutSet();

        if (!ThemedMessage.Show(this, Loc.T("Run_Confirm", rows.Count, merge ? Loc.T("Run_ConfirmMerge") : Loc.T("Run_ConfirmContainer", container)),
            Loc.T("Run_ConfirmTitle"), yesNo: true)) return;

        // an estimate still running is only a read-only look: stop it and wait for it to let go before the copy starts
        if (_scanning) { _scanCts?.Cancel(); while (_scanning) await Task.Delay(50); }
        SaveSettings();
        Fresh.IsChecked = false;   // "Start over" is for this run only: "Run again" and "Retry" must resume, or contacts and events would be copied twice
        _log.Clear(); _warnings = _errors = 0; UpdateCounts(); _folders.Clear(); _sets.Clear(); _viewing = -1; _pinned = false; _runRows.Clear();
        for (var i = 0; i < rows.Count; i++) _runRows.Add(new RunRow { Index = i + 1, Source = rows[i].Source, Target = rows[i].Target });
        _verifyOn = verify; _runStart = DateTime.Now; var parallel = Parallelism;
        _prog = new double[rows.Count]; _weights = new double[rows.Count]; _known = new bool[rows.Count];
        for (var i = 0; i < rows.Count; i++) if (_est.TryGetValue(rows[i].Source, out var e0)) { _weights[i] = Math.Max(1, e0.Items); _known[i] = true; }
        MailboxBar.Value = 0; TotalsText.Text = ""; PhaseText.Text = ""; EtaText.Text = Loc.T("Run_Starting");
        _timer.Tick -= Timer_Tick; _timer.Tick += Timer_Tick; _timer.Start();
        RunHeadline.Text = Loc.T("Run_Headline", rows.Count);
        FileButtons.Visibility = Visibility.Collapsed; _finished = false; _running = true; _closeAfterRun = false; _excelPath = null;
        StopButton.IsEnabled = true;   // a second run (Run again) must be stoppable too
        GoTo(7);

        _runLog = new RunLog();
        _runLog.Entry += (level, text) => Dispatcher.BeginInvoke(() => OnLog(level, text));
        TreeOptions MakeOptions() => new()
        {
            TargetContainer = merge ? "" : container, MergeWellKnown = merge, AllowNonEmpty = nonEmpty, Dedupe = dedupe, IncludePim = pim, PimOnly = pimOnly,
            IncludeOther = other, IncludeArchive = archive, IncludeRules = mailRules, IncludeSettings = mailboxSettings, IncludeRecoverable = recoverable, UpdateChanged = update, ReverifyAll = reverify,
            ExcludeWellKnown = flt.Exclude, ExcludeUserFolders = flt.ExcludeUser, CreatedOnOrAfter = flt.Since, MaxItemBytes = flt.MaxBytes, LeaveOutPimNames = leaveOut,
            AppOnly = true, MaxItems = int.MaxValue, Fresh = fresh, Verify = verify && !pimOnly,
        };
        var batch = new BatchCopier(cfg, rows, MakeOptions, _runLog, parallel);
        batch.MailboxChanged += p => Dispatcher.BeginInvoke(() => OnMailbox(p, rows.Count));
        batch.PhaseStepChanged += (n, k) => Dispatcher.BeginInvoke(() => OnPhaseStep(n, k, rows.Count));
        batch.VerifyProgressChanged += (n, done, all) => Dispatcher.BeginInvoke(() => OnVerifyProgress(n, done, all));
        _batch = batch;
        batch.FoldersDiscovered += (n, list) => Dispatcher.BeginInvoke(() => OnFolders(n, list));
        batch.FolderChanged += (n, p) => Dispatcher.BeginInvoke(() => OnFolderChanged(n, p));
        batch.TotalsChanged += (n, t) => Dispatcher.BeginInvoke(() => OnTotals(n, t));

        _cts = new CancellationTokenSource();
        string headline; BatchOutcome? outcome = null; string? runError = null;
        try
        {
            var o = await Task.Run(() => batch.RunAsync(_cts.Token));
            outcome = o;
            _resultsPath = BatchCopier.SaveResults(o);
            var notRun = o.Results.Count(r => r.State == MailboxState.Skipped);
            headline = Loc.T("Run_Finished", Parts(o.Done, o.Problems, o.Failed, notRun, true));
            if (o.Problems == 0 && o.Failed == 0 && notRun == 0) headline += verify ? " " + Loc.T("Run_AllCompared") : "";
            else headline += " " + Loc.T("Run_SelectRow");
        }
        catch (Exception ex) { _runLog.Error($"STOPPED: {ex.GetType().Name}: {ex.Message}", ex); headline = Loc.T("Run_StoppedByError", ex.Message); runError = ex.Message; }

        // the Excel report: written even when the run stopped early, so there is always something to hand over
        try
        {
            _excelPath = ResultsReport.SaveExcel(outcome?.Results ?? Array.Empty<MailboxProgress>(),
                new ReportInfo(_runStart, DateTime.Now - _runStart, ResultsReport.DescribeSettings(MakeOptions()), runError));
            _runLog.Info($"Excel report: {_excelPath}");
        }
        catch (Exception ex) { _excelPath = null; _runLog.Warn(Loc.T("Run_ExcelFailed", ex.Message)); }

        _runLog.Info($"\nFinished with {_runLog.Errors} errors and {_runLog.Warnings} warnings.");
        _runLog.SaveReport();
        _running = false; _finished = true; _timer.Stop(); _batch = null; ThrottleText.Visibility = Visibility.Collapsed;
        if (_closeAfterRun) { Close(); return; }   // the window was closed during the copy: everything is saved now, so let it go
        for (var i = 0; i < _prog.Length; i++) if (_runRows[i].State is MailboxState.Done or MailboxState.Problems or MailboxState.Failed) _prog[i] = 1;
        MailboxBar.Value = _runRows.All(r => r.State is MailboxState.Done or MailboxState.Problems or MailboxState.Failed) ? 1000 : MailboxBar.Value;
        EtaText.Text = Loc.T("Run_Took", Dur(DateTime.Now - _runStart)).Replace("..", ".");
        RunHeadline.Text = headline; PhaseText.Text = "";
        FileButtons.Visibility = Visibility.Visible;
        OpenExcelButton.Visibility = _excelPath != null ? Visibility.Visible : Visibility.Collapsed;
        OpenResultsButton.Visibility = _resultsPath != null ? Visibility.Visible : Visibility.Collapsed;
        OpenItemsButton.Visibility = File.Exists(_runLog.ItemsPath) ? Visibility.Visible : Visibility.Collapsed;
        ShowResults(outcome, runError, merge, container, pim, verify, DateTime.Now - _runStart);
        GoTo(8);
    }

    // =============================== results screen ===============================

    private string _summaryText = "";

    /// <summary>"Copied cleanly: 3 · Need a look: 1 · Failed: 1" (the last three only when they are not zero).</summary>
    private static string Parts(int done, int prob, int fail, int notRun, bool includeClean)
    {
        var parts = new List<string>();
        if (includeClean) parts.Add(Loc.T("Part_Clean", done));
        if (prob > 0) parts.Add(Loc.T("Part_Problems", prob));
        if (fail > 0) parts.Add(Loc.T("Part_Failed", fail));
        if (notRun > 0) parts.Add(Loc.T("Part_NotRun", notRun));
        return string.Join(" · ", parts);
    }

    private void ShowResults(BatchOutcome? o, string? error, bool merge, string container, bool pim, bool verify, TimeSpan took)
    {
        var results = o?.Results ?? (IReadOnlyList<MailboxProgress>)Array.Empty<MailboxProgress>();
        _lastResults = results;
        var done = results.Count(r => r.State == MailboxState.Done); var prob = results.Count(r => r.State == MailboxState.Problems);
        var fail = results.Count(r => r.State == MailboxState.Failed); var notRun = results.Count(r => r.State == MailboxState.Skipped);
        var oc = results.Select(r => r.Outcome).Where(x => x != null).Select(x => x!).ToList();
        var copied = oc.Sum(x => x.Imported); var already = oc.Sum(x => x.AlreadyDone); var failedItems = oc.Sum(x => x.Failed);
        var vOk = oc.Where(x => x.Verification != null).Sum(x => x.Verification!.Identical + x.Verification!.Earlier); var vAll = oc.Where(x => x.Verification != null).Sum(x => x.Verification!.Paired + x.Verification!.Earlier);
        var vBad = oc.Where(x => x.Verification != null).Sum(x => x.Verification!.Different + x.Verification!.Unpaired);
        var clean = o != null && prob == 0 && fail == 0 && notRun == 0 && failedItems == 0 && vBad == 0;

        // Banner colors come from the palette (background brush, border brush), so they follow the theme.
        (string Title, string Sub, string Back, string Border) banner =
            error != null ? (Loc.T("Res_Stopped"), error, "DangerBgBrush", "DangerBrush")
            : clean ? (Loc.T("Res_Complete"), verify && vAll > 0 ? Loc.T("Res_CompleteVerified", done, vAll.ToString("N0")) : Loc.T("Res_CompleteSub", done), "SuccessBgBrush", "SuccessBrush")
            : notRun > 0 && fail == 0 && prob == 0 ? (Loc.T("Res_StoppedEarly"), Loc.T("Res_StoppedEarlySub", done, notRun), "WarningBgBrush", "WarningBrush")
            : (Loc.T("Res_NeedLook"), Loc.T("Res_NeedLookSub", done, results.Count, Parts(done, prob, fail, notRun, false)).Trim(), fail > 0 ? "DangerBgBrush" : "WarningBgBrush", fail > 0 ? "DangerBrush" : "WarningBrush");
        ResultBanner.Background = ThemeManager.Brush(banner.Back);
        ResultBanner.BorderBrush = ThemeManager.Brush(banner.Border);
        ResultTitle.Text = banner.Title; ResultSub.Text = banner.Sub;

        StatsList.ItemsSource = new[]
        {
            new StatItem(Loc.T("Stat_Mailboxes"), Loc.T("Stat_Of", done, results.Count)),
            new StatItem(Loc.T("Stat_Messages"), copied.ToString("N0")),
            new StatItem(Loc.T("Stat_Already"), already.ToString("N0")),
            new StatItem(Loc.T("Stat_Failed"), failedItems.ToString("N0")),
            new StatItem(Loc.T("Stat_Verified"), verify && vAll > 0 ? Loc.T("Stat_Of", vOk.ToString("N0"), vAll.ToString("N0")) : verify ? Loc.T("Stat_None") : Loc.T("Stat_NotChecked")),
            new StatItem(Loc.T("Stat_Time"), Dur(took)),
        };

        ResultGrid.ItemsSource = results.Select(r => new ResultRow
        {
            Source = r.Row.Source, Target = r.Row.Target,
            Result = r.State is MailboxState.Done or MailboxState.Problems or MailboxState.Failed or MailboxState.Skipped ? RunRow.StateName(r.State, running: false) : "",
            StatusLevel = r.State switch { MailboxState.Done => "Ready", MailboxState.Problems => "Look", MailboxState.Failed => "Error", _ => "" },
            Copied = r.Outcome?.Imported.ToString("N0") ?? "–", AlreadyThere = r.Outcome?.AlreadyDone.ToString("N0") ?? "–", Failed = r.Outcome?.Failed.ToString("N0") ?? "–",
            Verified = r.Outcome?.Verification is { } v ? Loc.T("Stat_Of", (v.Identical + v.Earlier).ToString("N0"), (v.Paired + v.Earlier).ToString("N0")) : verify ? "–" : Loc.T("Stat_NotChecked"),
            Notes = r.State == MailboxState.Done ? "" : r.Message,
            HasProblem = r.State is MailboxState.Problems or MailboxState.Failed,
            Folders = r.Outcome?.FolderResults,
        }).ToList();
        ResultFolderExpander.Visibility = Visibility.Collapsed; ResultFolderGrid.ItemsSource = null;

        var steps = new List<string>();
        if (error != null || fail > 0 || prob > 0 || notRun > 0) steps.Add(Loc.T("Next_Problems"));
        steps.Add(merge ? Loc.T("Next_SpotMerge") : Loc.T("Next_SpotContainer", container));
        if (pim) steps.Add(Loc.T("Next_Pim"));
        steps.Add(Loc.T("Next_Rerun"));
        steps.Add(Loc.T("Next_Cleanup"));
        NextSteps.Text = string.Join("\n", steps.Select((s, i) => $"{i + 1}. {s}"));

        _summaryText = Loc.T("Sum_Header", banner.Title) + "\n" + banner.Sub + "\n"
            + (verify ? Loc.T("Sum_LineVerified", done, results.Count, copied.ToString("N0"), already.ToString("N0"), failedItems.ToString("N0"), vOk.ToString("N0"), vAll.ToString("N0"), Dur(took))
                      : Loc.T("Sum_Line", done, results.Count, copied.ToString("N0"), already.ToString("N0"), failedItems.ToString("N0"), Dur(took))) + "\n"
            + string.Join("\n", results.Select(r => $"  {r.Row.Source} -> {r.Row.Target}: {RunRow.StateName(r.State, running: false)}" + (r.Message != "" ? $" ({r.Message})" : "")));
    }

    /// <summary>Selecting a mailbox in the results shows how each of its folders went.</summary>
    private void ResultGrid_SelectionChanged(object s, SelectionChangedEventArgs e)
    {
        var folders = (ResultGrid.SelectedItem as ResultRow)?.Folders;
        if (folders == null || folders.Count == 0) { ResultFolderExpander.Visibility = Visibility.Collapsed; ResultFolderGrid.ItemsSource = null; return; }
        ResultFolderGrid.ItemsSource = folders.Select(f => new FolderRow
        {
            Path = f.Path, Display = new string(' ', f.Path.Count(c => c == '.') * 3) + (f.Name != "" ? f.Name : f.Path), WellKnown = f.Kind, Items = f.Items,
            Imported = f.Copied, AlreadyDone = f.AlreadyDone, Failed = f.Failed, InTarget = f.TargetCount?.ToString("N0") ?? "", Status = f.Status,
        }).ToList();
        ResultFolderExpander.Visibility = Visibility.Visible; ResultFolderExpander.IsExpanded = true;
    }

    private void CopySummary_Click(object s, RoutedEventArgs e) { try { Clipboard.SetText(_summaryText); } catch { } }
    private void RunAgain_Click(object s, RoutedEventArgs e) { if (_running) return; _skipSources.Clear(); GoTo(6); }

    /// <summary>Back to Review with only the mailboxes that did not finish cleanly: the clean ones are not read, copied or compared again.</summary>
    private void Permissions_Click(object s, RoutedEventArgs e)
    {
        if (_running) return;
        var rows = _lastResults?.Select(r => r.Row).ToList();
        if (rows == null || rows.Count == 0) rows = ReadyRows().Select(m => new MapRow(m.Source.Trim(), TargetUpn(m.Target))).ToList();
        var prot = ProtectedList();
        new PermissionsDialog(rows, u => prot.Contains(u, StringComparer.OrdinalIgnoreCase), prot) { Owner = this }.ShowDialog();
    }

    private void Groups_Click(object s, RoutedEventArgs e)
    {
        if (_running) return;
        var sReg = SourcePanel.Selected; var tReg = TargetPanel.Selected;
        var sSecret = sReg?.GetClientSecret(); var tSecret = tReg?.GetClientSecret();
        if (sReg == null || tReg == null || sSecret == null || tSecret == null) { ThemedMessage.Show(this, Loc.T("Run_NoSecret"), Loc.T("Run_CannotStart"), warning: true); return; }
        var prot = ProtectedList();
        new GroupsDialog((sTenant, tTenant) => new CopyConfig(new SideConfig(sTenant, sReg.ClientId, "", sReg.ClientId, sSecret), new SideConfig(tTenant, tReg.ClientId, "", tReg.ClientId, tSecret), prot)) { Owner = this }.ShowDialog();
    }

    private void RetryProblems_Click(object s, RoutedEventArgs e)
    {
        if (_running || _lastResults == null) return;
        _skipSources = _lastResults.Where(r => r.State == MailboxState.Done).Select(r => r.Row.Source).ToHashSet(StringComparer.OrdinalIgnoreCase);
        GoTo(6);
    }

    private void OnMailbox(MailboxProgress p, int total)
    {
        if (p.Index < 1 || p.Index > _runRows.Count) return;
        var row = _runRows[p.Index - 1]; row.State = p.State; row.Message = p.Message;
        if (p.State == MailboxState.Running)
        {
            _sets[p.Index] = new FolderSet();
            // the view moves to a mailbox that has just started once the one on screen is finished (unless the person pinned it by clicking its row)
            if (_viewing < 1 || (!_pinned && _runRows[_viewing - 1].State != MailboxState.Running)) ViewMailbox(p.Index);
        }
        else if (p.Index == _viewing && !_pinned && _runRows.FirstOrDefault(r => r.State == MailboxState.Running) is { } running) ViewMailbox(running.Index);
        if (p.State is MailboxState.Done or MailboxState.Problems or MailboxState.Failed or MailboxState.Skipped) _prog[p.Index - 1] = 1;
        RecalcProgress();
    }

    /// <summary>The engine reports the phase number (1 to 6); the app shows that phase in the chosen language and moves the mailbox's progress.</summary>
    private void OnPhaseStep(int n, int k, int total)
    {
        var phaseText = Loc.T("Run_Phase", n, total, $"[{k}/6] " + Loc.T("Phase_" + k));
        if (_sets.TryGetValue(n, out var ps)) ps.Phase = phaseText;
        if (n == _viewing) PhaseText.Text = phaseText;
        if (n >= 1 && n <= _prog.Length)
        {
            _prog[n - 1] = k <= 3 ? OverheadShare * k / 3 : k == 4 ? OverheadShare : OverheadShare + CopyShare;
            RecalcProgress();
        }
    }

    /// <summary>The comparison fills the rest of the mailbox's share.</summary>
    private void OnVerifyProgress(int n, int done, int all)
    {
        if (!_running || n < 1 || n > _prog.Length || all <= 0) return;
        var after = OverheadShare + CopyShare;
        _prog[n - 1] = Math.Max(_prog[n - 1], after + (1 - after) * done / all);
        RecalcProgress();
    }

    private void OnTotals(int n, TreeTotals t)
    {
        var totalsText = Loc.T("Run_Totals", n, (t.Imported + t.AlreadyDone + t.Failed).ToString("N0"), t.Total.ToString("N0"), t.Imported.ToString("N0"), t.AlreadyDone.ToString("N0"), t.Failed.ToString("N0"));
        if (_sets.TryGetValue(n, out var ts)) ts.Totals = totalsText;
        if (n == _viewing) TotalsText.Text = totalsText;
        if (n < 1 || n > _prog.Length) return;
        if (t.Total > 0 && !_known[n - 1]) { _weights[n - 1] = t.Total; _known[n - 1] = true; }
        if (t.Total > 0) _prog[n - 1] = Math.Max(_prog[n - 1], OverheadShare + CopyShare * Math.Min(1.0, (t.Imported + t.AlreadyDone + t.Failed) / (double)t.Total));
        RecalcProgress();
    }

    private void Timer_Tick(object? s, EventArgs e)
    {
        if (!_running) return;
        RecalcProgress();
        var limit = _batch?.CurrentLimit ?? 4;   // below 4 while Microsoft is throttling
        ThrottleText.Visibility = limit < 4 ? Visibility.Visible : Visibility.Collapsed;
        if (limit < 4) ThrottleText.Text = Loc.T("Run_Throttled", limit);
    }

    /// <summary>Overall progress is each mailbox's progress weighted by its message count (estimated, or the average of the known ones until its tree is read).</summary>
    private void RecalcProgress()
    {
        if (_prog.Length == 0) return;
        var knownW = _weights.Where((w, i) => _known[i]).ToList();
        var fallback = knownW.Count > 0 ? knownW.Average() : 1.0;
        var w = _weights.Select((x, i) => _known[i] ? x : fallback).ToArray();
        var total = w.Sum(); var f = total > 0 ? w.Select((x, i) => x * _prog[i]).Sum() / total : 0;
        f = Math.Clamp(f, 0, 1);
        MailboxBar.Value = f * 1000;
        var elapsed = DateTime.Now - _runStart;
        var finished = _runRows.Count(r => r.State is MailboxState.Done or MailboxState.Problems or MailboxState.Failed or MailboxState.Skipped);
        string eta = f >= 0.03 && elapsed.TotalSeconds >= 20 ? Loc.T("Run_EtaLeft", Dur(TimeSpan.FromSeconds(elapsed.TotalSeconds * (1 - f) / f)))
            : _estRange != "" ? Loc.T("Run_EtaEstimated", _estRange) : Loc.T("Run_EtaEstimating");
        EtaText.Text = Loc.T("Run_Eta", f, finished, _runRows.Count, eta, Dur(elapsed));
    }

    private static string Dur(TimeSpan t) =>
        t.TotalSeconds < 60 ? Loc.T("Dur_Under") : t.TotalMinutes < 60 ? Loc.T("Dur_Min", Math.Round(t.TotalMinutes)) : Loc.T("Dur_HourMin", (int)t.TotalHours, t.Minutes);

    // =============================== estimate (read-only scan of the selected mailboxes) ===============================

    private void SkipEstimate_Click(object s, RoutedEventArgs e) => _scanCts?.Cancel();

    private async Task EstimateAsync()
    {
        var rows = ReadyRows().Select(m => new MapRow(m.Source.Trim(), TargetUpn(m.Target))).ToList();
        var sReg = SourcePanel.Selected; var tReg = TargetPanel.Selected;
        var sSecret = sReg?.GetClientSecret(); var tSecret = tReg?.GetClientSecret();
        if (rows.Count == 0 || sReg == null || tReg == null || sSecret == null || tSecret == null) { _est.Clear(); _estRange = ""; _estKey = ""; EstimateText.Text = Loc.T("Est_NeedsConn"); return; }
        var cfg = new CopyConfig(new SideConfig(sReg.TenantId, sReg.ClientId, "", sReg.ClientId, sSecret), new SideConfig(tReg.TenantId, tReg.ClientId, "", tReg.ClientId, tSecret), ProtectedList());
        var flt0 = ReadFilters(); var leaveOut0 = LeaveOutSet(); var pimOnlyScan = PimOnlyOn; var mergeScan = Merge; var pimScan = WantsPim; var otherScan = WantsOther; var archiveScan = WantsArchive; var rulesScan = WantsRules; var needSettings = WantsRules || WantsSettings; var recoverScan = WantsRecoverable; var verify = Verify.IsChecked == true && !pimOnlyScan;

        // Walking every folder of every mailbox takes a while, so going Back and Next again, with nothing changed, keeps the estimate it already has.
        var parallelEst = Parallelism;
        var key = string.Join("|", rows.Select(r => r.Source + ">" + r.Target)) + $"#{parallelEst}#{pimOnlyScan}{mergeScan}{pimScan}{verify}{otherScan}{archiveScan}{rulesScan}{recoverScan}{needSettings}#{string.Join(",", flt0.Exclude.OrderBy(x => x))}{flt0.ExcludeUser}{flt0.Since:O}{flt0.MaxBytes}#{string.Join(",", leaveOut0.OrderBy(x => x))}#{sReg.ClientId}{tReg.ClientId}";
        if (key == _estKey && _est.Count > 0) return;
        _scanCts?.Cancel();
        var gen = ++_scanGen;   // an older scan that is still winding down must not touch the screen any more
        _est.Clear(); _estRange = ""; _estKey = "";

        _scanning = true; EstimateBar.Visibility = SkipEstimateButton.Visibility = Visibility.Visible; EstimateBar.Value = 0;
        EstimateText.Text = Loc.T("Est_Reading", rows.Count); UpdateNav();
        _scanCts = new CancellationTokenSource();
        var token = _scanCts.Token;
        var log = new RunLog(); log.Hide(sSecret, tSecret);
        var batch = new BatchCopier(cfg, rows, () => pimOnlyScan ? new TreeOptions { MergeWellKnown = true, IncludePim = true, PimOnly = true, ScanOnly = true, AppOnly = true, MaxItems = int.MaxValue, LeaveOutPimNames = leaveOut0 } : new TreeOptions { TargetContainer = mergeScan ? "" : "scan", MergeWellKnown = mergeScan, IncludePim = pimScan, IncludeOther = otherScan, IncludeArchive = archiveScan, IncludeRules = rulesScan, IncludeRecoverable = recoverScan, ScanOnly = true, AppOnly = true, MaxItems = int.MaxValue, ExcludeWellKnown = flt0.Exclude, ExcludeUserFolders = flt0.ExcludeUser, CreatedOnOrAfter = flt0.Since, MaxItemBytes = flt0.MaxBytes, LeaveOutPimNames = leaveOut0 }, log);
        var done = 0;
        batch.MailboxChanged += p => { if (p.State != MailboxState.Running) Dispatcher.BeginInvoke(() => { if (gen == _scanGen) EstimateBar.Value = ++done / (double)rows.Count; }); };
        BatchOutcome? outcome = null; string? error = null;
        try { outcome = await Task.Run(() => batch.RunAsync(token)); }
        catch (Exception ex) { error = ex.Message; }
        if (gen != _scanGen) return;   // a newer estimate has taken over; leave the screen to it
        _scanning = false; EstimateBar.Visibility = SkipEstimateButton.Visibility = Visibility.Collapsed;

        if (token.IsCancellationRequested) { EstimateText.Text = Loc.T("Est_Skipped"); UpdateNav(); return; }
        if (outcome == null) { EstimateText.Text = Loc.T("Est_Failed", Friendly(error ?? "")); UpdateNav(); return; }

        _estKey = key;
        foreach (var r in outcome.Results.Where(r => r.Outcome != null)) _est[r.Row.Source] = (r.Outcome!.Listed, r.Outcome.Bytes);
        var items = _est.Values.Sum(v => v.Items); var mb = _est.Values.Sum(v => v.Bytes) / 1048576.0;
        // Mailboxes at the same time help less than linearly (shared limits, the longest mailbox decides): a rough 70% of the ideal gain per extra mailbox.
        var speedUp = 1 + (Math.Min(parallelEst, rows.Count) - 1) * 0.7;
        var secs = (rows.Count * SecPerMailbox + items * (SecPerMessageCopy + (verify ? SecPerMessageVerify : 0))) / speedUp;
        var lo = TimeSpan.FromSeconds(secs * 0.8); var hi = TimeSpan.FromSeconds(secs * 1.8);
        _estRange = Dur(lo) == Dur(hi) ? Dur(hi) : $"{(lo.TotalMinutes < 60 ? Math.Round(lo.TotalMinutes).ToString() : Dur(lo))}–{Dur(hi)}";
        var sb = new StringBuilder();
        sb.AppendLine(Loc.T("Est_Summary", items.ToString("N0"), mb.ToString("N0"), _est.Count));
        sb.AppendLine(Loc.T("Est_Time", _estRange).Replace("..", "."));
        sb.Append(parallelEst > 1 ? Loc.T("Est_BasisParallel", parallelEst) : Loc.T("Est_Basis"));
        var failed = outcome.Results.Where(r => r.State == MailboxState.Failed).ToList();
        if (failed.Count > 0) sb.Append("\n\n" + Loc.T("Est_Unreadable", failed.Count, Friendly(failed[0].Message)));
        EstimateText.Text = sb.ToString();
        try
        {
            var found = await Task.Run(() => Readiness.CheckAsync(cfg, rows, archiveScan, needSettings, log, token));
            if (gen != _scanGen) return;
            EstimateText.Text = sb + "\n\n" + ReadinessText(found, mergeScan);
        }
        catch (Exception ex) { log.Warn($"The readiness check did not finish: {ex.Message}"); }
        UpdateNav();
    }


    /// <summary>What the read-only look at each pair found, as counts; row numbers are those of the mailbox list.</summary>
    private static string ReadinessText(IReadOnlyList<ReadinessFinding> found, bool merge)
    {
        var lines = new List<string>();
        void Add(string key, IEnumerable<ReadinessFinding> which)
        {
            var list = which.Select(f => "#" + f.Row).ToList();
            if (list.Count > 0) lines.Add("• " + Loc.T(key, list.Count + " (" + string.Join(", ", list.Take(12)) + (list.Count > 12 ? ", …" : "") + ")"));
        }
        Add("Ready_Unreachable", found.Where(f => f.TargetUnreachable));
        if (merge) Add("Ready_HasMail", found.Where(f => f.TargetInboxItems > 0));
        foreach (var (permission, side, which) in new[] { ("MailboxSettings.Read", "Col_Source", found.Where(f => f.NoSourceSettings)), ("MailboxSettings.ReadWrite", "Col_Target", found.Where(f => f.NoTargetSettings)) })
            if (which.Any()) lines.Add($"• {Loc.T(side)}: " + Loc.T("Chk_NotGranted", permission, Loc.T("Chk_WhyRulesSettings")).Trim().Replace("  ", " "));
        Add("Ready_NoArchive", found.Where(f => f.NoTargetArchive));
        Add("Ready_Types", found.Where(f => f.SourcePurpose is "shared" or "room" or "equipment"));
        return Loc.T("Ready_Title") + "\n" + (lines.Count == 0 ? Loc.T("Ready_Ok") : string.Join("\n", lines));
    }

    private void OnFolders(int n, IReadOnlyList<FolderInfo> list)
    {
        var set = _sets[n] = new FolderSet();
        foreach (var f in list)
        {
            // The folder's name is shown here, on the screen only. It is never written to a log; the position (Path) stays the key.
            var row = new FolderRow { Path = f.Path, Display = new string(' ', f.Depth * 3) + (f.Name != "" ? f.Name : f.Path), WellKnown = f.WellKnown, Items = f.ItemCount };
            set.ByPath[f.Path] = row; set.Rows.Add(row);
        }
        if (n == _viewing) ViewMailbox(n);
    }

    private void OnFolderChanged(int n, FolderProgress p)
    {
        if (!_sets.TryGetValue(n, out var set) || !set.ByPath.TryGetValue(p.Path, out var r)) return;
        if (p.Status == "Mismatch") { r.Status = "Mismatch"; return; }
        r.Imported = p.Imported; r.AlreadyDone = p.AlreadyDone; r.Failed = p.Failed; r.Status = p.Status;
    }

    /// <summary>Shows one mailbox's folder detail, totals and phase on the Copy step. Several mailboxes can run at once; the screen follows one of them.</summary>
    private void ViewMailbox(int n)
    {
        _viewing = n;
        _folders.Clear();
        if (!_sets.TryGetValue(n, out var set)) { TotalsText.Text = ""; return; }
        foreach (var r in set.Rows) _folders.Add(r);
        TotalsText.Text = set.Totals; if (_running) PhaseText.Text = set.Phase;
    }

    /// <summary>Clicking a mailbox row shows that mailbox's folders (and keeps showing it until the person picks another).</summary>
    private void RunGrid_SelectionChanged(object s, SelectionChangedEventArgs e)
    {
        if (RunGrid.SelectedItem is RunRow r && _sets.ContainsKey(r.Index)) { _pinned = true; ViewMailbox(r.Index); }
    }

    private void Stop_Click(object s, RoutedEventArgs e) { _cts?.Cancel(); StopButton.IsEnabled = false; PhaseText.Text = Loc.T("Run_Stopping"); }

    private void NewMigration()
    {
        _finished = false; _runRows.Clear(); _folders.Clear(); _sets.Clear(); _viewing = -1; _pinned = false; _log.Clear();
        _skipSources.Clear(); _lastResults = null; _estKey = ""; Fresh.IsChecked = false;
        FileButtons.Visibility = Visibility.Collapsed; StopButton.IsEnabled = true;
        GoTo(3);
    }

    // =============================== log and files ===============================

    private void OnLog(LogLevel level, string text)
    {
        if (level == LogLevel.Warn) _warnings++; else if (level == LogLevel.Error) _errors++;
        // follow the newest line only while the view is already at the bottom: someone scrolled up to read is left alone
        _logScroll ??= FindScrollViewer(LogList);
        var follow = _logScroll == null || _logScroll.ScrollableHeight <= 0 || _logScroll.VerticalOffset >= _logScroll.ScrollableHeight - 2;
        _log.Add(new LogLine { Level = level, Text = $"{DateTime.Now:HH:mm:ss}  {text}" });
        while (_log.Count > MaxLogLines) _log.RemoveAt(0);
        UpdateCounts();
        if (follow && LogList.Items.Count > 0) LogList.ScrollIntoView(LogList.Items[^1]);
    }

    private static ScrollViewer? FindScrollViewer(DependencyObject d)
    {
        if (d is ScrollViewer sv) return sv;
        for (var i = 0; i < System.Windows.Media.VisualTreeHelper.GetChildrenCount(d); i++)
            if (FindScrollViewer(System.Windows.Media.VisualTreeHelper.GetChild(d, i)) is { } found) return found;
        return null;
    }

    private void UpdateCounts() => CountsText.Text = Loc.T("Run_Counts", _errors, _warnings);
    private void LogFilter_Click(object s, RoutedEventArgs e) => _logView.Refresh();

    private void OpenReports_Click(object s, RoutedEventArgs e)
    {
        var dir = System.IO.Path.Combine(AppData, "reports"); Directory.CreateDirectory(dir);
        Process.Start(new ProcessStartInfo(dir) { UseShellExecute = true });
    }

    private void OpenResults_Click(object s, RoutedEventArgs e) { if (_resultsPath != null && File.Exists(_resultsPath)) Process.Start(new ProcessStartInfo(_resultsPath) { UseShellExecute = true }); }
    private void OpenItems_Click(object s, RoutedEventArgs e) { if (_runLog != null && File.Exists(_runLog.ItemsPath)) Process.Start(new ProcessStartInfo(_runLog.ItemsPath) { UseShellExecute = true }); }
    private void OpenLog_Click(object s, RoutedEventArgs e) { if (_runLog != null && File.Exists(_runLog.FullLogPath)) Process.Start(new ProcessStartInfo(_runLog.FullLogPath) { UseShellExecute = true }); }

    private void OpenExcel_Click(object s, RoutedEventArgs e) { if (_excelPath != null && File.Exists(_excelPath)) Process.Start(new ProcessStartInfo(_excelPath) { UseShellExecute = true }); }

    private void Window_Closing(object? s, CancelEventArgs e)
    {
        _scanCts?.Cancel();
        if (!_running) return;
        if (_closeAfterRun) { e.Cancel = true; return; }   // already stopping: the window closes by itself once the results are saved
        if (!ThemedMessage.Show(this, Loc.T("Run_Closing"), Loc.T("Run_ClosingTitle"), yesNo: true, warning: true)) { e.Cancel = true; return; }
        // Stop the copy and keep the window until it has stopped, so the results, the Excel report and the log are written before the process ends.
        _closeAfterRun = true; e.Cancel = true; _cts?.Cancel(); StopButton.IsEnabled = false; PhaseText.Text = Loc.T("Run_Stopping");
    }

    // =============================== save and open a migration ===============================

    private MigrationFile CaptureMigration()
    {
        var f = ReadFilters(); var left = f.Exclude.OrderBy(x => x).ToList(); if (f.ExcludeUser) left.Add("user");
        return new MigrationFile
        {
            SourceRegistration = AppRegistrationStore.KeyOf(SourcePanel.Selected), TargetRegistration = AppRegistrationStore.KeyOf(TargetPanel.Selected),
            Mailboxes = _map.Select(m => new MigrationRow { Source = m.Source, Target = m.Target.Trim() }).ToList(),
            PimOnly = PimOnlyOn, Merge = ModeMerge.IsChecked == true, ContainerName = ContainerName.Text.Trim(),
            IncludePim = IncludePim.IsChecked == true, IncludeOther = IncludeOther.IsChecked == true, IncludeArchive = IncludeArchive.IsChecked == true, IncludeRules = IncludeRules.IsChecked == true, IncludeSettings = IncludeSettings.IsChecked == true, IncludeRecoverable = IncludeRecoverable.IsChecked == true, UpdateChanged = WantsUpdate, ReverifyAll = WantsReverify, Dedupe = Dedupe.IsChecked == true, Verify = Verify.IsChecked == true, AllowNonEmpty = AllowNonEmpty.IsChecked == true,
            Parallel = Parallelism, LeaveOutFolders = left, Since = f.Since != null ? SinceDate.SelectedDate?.ToString("yyyy-MM-dd", System.Globalization.CultureInfo.InvariantCulture) : null, LeaveOutCalendars = LeaveOutList(), ProtectedMailboxes = ProtectedList(), MaxMb = f.MaxBytes > 0 ? (int)(f.MaxBytes / 1048576) : null,
        };
    }

    private void SaveMigration_Click(object s, RoutedEventArgs e)
    {
        var dlg = new Microsoft.Win32.SaveFileDialog { Filter = Loc.T("Mig_FileFilter"), FileName = "migration" + MigrationFile.Extension, Title = Loc.T("Mig_SaveTitle") };
        if (dlg.ShowDialog(this) != true) return;
        try { CaptureMigration().Save(dlg.FileName); ThemedMessage.Show(this, Loc.T("Mig_Saved"), Loc.T("Mig_SaveTitle")); }
        catch (Exception ex) { ThemedMessage.Show(this, ex.Message, Loc.T("Reg_SaveFailedTitle"), warning: true); }
    }

    private void OpenMigration_Click(object s, RoutedEventArgs e)
    {
        var dlg = new Microsoft.Win32.OpenFileDialog { Filter = Loc.T("Mig_FileFilter"), Title = Loc.T("Mig_OpenTitle") };
        if (dlg.ShowDialog(this) != true) return;
        try { ApplyMigration(MigrationFile.Load(dlg.FileName)); }
        catch (Exception ex) { ThemedMessage.Show(this, ex.Message, Loc.T("Mig_ReadFail"), warning: true); return; }
        ThemedMessage.Show(this, Loc.T("Mig_Loaded"), Loc.T("Mig_OpenTitle"));
        GoTo(1);
    }

    /// <summary>Sets the registrations and every option from a saved migration. The mailboxes and matches are put back when the source list is loaded and the map is built.</summary>
    private void ApplyMigration(MigrationFile m)
    {
        if (_regs.FindByKey(m.SourceRegistration) is { } s) SourcePanel.Select(s);
        if (_regs.FindByKey(m.TargetRegistration) is { } t) TargetPanel.Select(t);
        SourcePanel.SetResult("", null); SourcePanel.SetChecks("", true); TargetPanel.SetResult("", null); TargetPanel.SetChecks("", true);
        _sourceOk = _targetOk = false; _boxes.Clear(); _map.Clear(); _targetBoxes = new(); _targetAddrs.Clear(); _mapStale = true; _skipSources.Clear(); _estKey = "";

        _pendingSources = new HashSet<string>(StringComparer.OrdinalIgnoreCase); _pendingTargets = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var r in m.Mailboxes) if (r.Source != "") { _pendingSources.Add(r.Source); _pendingTargets.TryAdd(r.Source, r.Target); }

        PimOnly.IsChecked = m.PimOnly; ModeMerge.IsChecked = m.Merge; ModeContainer.IsChecked = !m.Merge;
        if (m.ContainerName != "") ContainerName.Text = m.ContainerName;
        IncludePim.IsChecked = m.IncludePim; IncludeOther.IsChecked = m.IncludeOther; IncludeArchive.IsChecked = m.IncludeArchive; IncludeRules.IsChecked = m.IncludeRules; IncludeSettings.IsChecked = m.IncludeSettings; IncludeRecoverable.IsChecked = m.IncludeRecoverable; UpdateChanged.IsChecked = m.UpdateChanged; ReverifyAll.IsChecked = m.ReverifyAll; Dedupe.IsChecked = m.Dedupe; Verify.IsChecked = m.Verify; AllowNonEmpty.IsChecked = m.AllowNonEmpty;
        bool Left(string k) => m.LeaveOutFolders.Contains(k, StringComparer.OrdinalIgnoreCase);
        FolderInbox.IsChecked = Left("inbox"); FolderSent.IsChecked = Left("sentitems"); FolderDrafts.IsChecked = Left("drafts"); FolderDeleted.IsChecked = Left("deleteditems");
        FolderJunk.IsChecked = Left("junkemail"); FolderArchive.IsChecked = Left("archive"); FolderUser.IsChecked = Left("user");
        DateFilter.IsChecked = DateTime.TryParseExact(m.Since, "yyyy-MM-dd", System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.None, out var since);
        SinceDate.SelectedDate = DateFilter.IsChecked == true ? since : null;
        ParallelBox.SelectedIndex = Math.Clamp(m.Parallel, 1, BatchCopier.MaxParallelism) - 1;
        SizeFilter.IsChecked = m.MaxMb is > 0; if (m.MaxMb is > 0) MaxMb.Text = m.MaxMb.Value.ToString();
        if (m.LeaveOutCalendars.Count > 0) LeaveOutCal.Text = string.Join(Environment.NewLine, m.LeaveOutCalendars);
        Protected.Text = string.Join(Environment.NewLine, ProtectedList().Union(m.ProtectedMailboxes, StringComparer.OrdinalIgnoreCase));
        Fresh.IsChecked = false;
        Mode_Changed(this, null!); Option_Changed(this, (RoutedEventArgs)null!);
        UpdateNav();
    }
}
