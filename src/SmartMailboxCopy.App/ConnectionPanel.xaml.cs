using System.Windows;
using System.Windows.Controls;
using SmartMailboxCopy.App.Localization;

namespace SmartMailboxCopy.App;

/// <summary>The Source and Target steps: pick a saved app registration, see what it needs, and test the connection.</summary>
public partial class ConnectionPanel : UserControl
{
    public ConnectionPanel() => InitializeComponent();

    public event Action? ManageRequested, TestRequested, SelectionChangedByUser;
    private bool _syncing;

    /// <summary>Keep the permission list closed until the check finds a required one missing.</summary>
    public bool StartFolded { get; set; }

    public AppRegistration? Selected => Combo.SelectedItem as AppRegistration;

    public void Setup(string intro, string permissionsIntro, IReadOnlyList<PermissionRow> permissions)
    {
        IntroText.Text = intro; IntroText.Visibility = intro == "" ? Visibility.Collapsed : Visibility.Visible; PermissionsIntro.Text = permissionsIntro; SetPermissions(permissions);
    }

    public void SetRegistrations(IEnumerable<AppRegistration> regs, AppRegistration? keep)
    {
        _syncing = true;
        Combo.ItemsSource = null; Combo.ItemsSource = regs.ToList();
        Combo.SelectedItem = keep != null && regs.Contains(keep) ? keep : null;
        _syncing = false;
        ShowDetail();
    }

    public void Select(AppRegistration? r) { _syncing = true; Combo.SelectedItem = r; _syncing = false; ShowDetail(); }

    public void SetResult(string text, bool? ok)
    {
        ResultText.Text = text;
        ResultText.Foreground = ThemeManager.Brush(ok == true ? "SuccessBrush" : ok == false ? "DangerTextBrush" : "TextTertiaryBrush");
    }

    /// <summary>Shows each permission once: as a plain list before the connection is checked, and with what was granted afterward.</summary>
    public void SetPermissions(IReadOnlyList<PermissionRow> rows)
    {
        var all = rows.Where(r => r.Required).All(r => r.Granted == true) && rows.Any(r => r.Required);
        PermissionsBox.Header = all ? "✓  " + Loc.T("Chk_AllGranted") : Loc.T("Conn_PermsTitle");
        // folded from the start where asked; a missing required permission always opens it
        PermissionsBox.IsExpanded = StartFolded ? rows.Any(r => r.Required && r.Granted == false) : !all;
        NeededList.ItemsSource = rows.Where(r => r.Required).ToList(); OptionalList.ItemsSource = rows.Where(r => !r.Required).ToList();
        PermissionAdvice.Text = Loc.T("Chk_AddMissing") + "\n" + Loc.T("Chk_ScopedNote");
        PermissionAdvice.Visibility = rows.Any(r => r.Required && r.Granted == false) ? Visibility.Visible : Visibility.Collapsed;
    }

    public void SetBusy(bool busy) { TestButton.IsEnabled = !busy; Combo.IsEnabled = !busy; }

    private void ShowDetail()
    {
        Detail.Text = Selected is { } r
            ? Loc.T("Conn_Detail", r.TenantId, r.ClientId, Loc.T(r.HasCertificate ? "Conn_CertSaved" : r.HasClientSecret ? "Conn_SecretSaved" : "Conn_SecretMissing"))
            : Loc.T("Conn_NothingSelected");
    }

    private void Combo_Changed(object s, SelectionChangedEventArgs e)
    {
        ShowDetail();
        if (_syncing) return;
        SetResult("", null);
        SelectionChangedByUser?.Invoke();
    }

    /// <summary>Copies just the permission names, one per line, ready to paste into a ticket or a script (the notes beside them are left out).</summary>
    private void CopyPerms_Click(object s, RoutedEventArgs e)
    {
        var names = NeededList.Items.Cast<PermissionRow>().Concat(OptionalList.Items.Cast<PermissionRow>()).Select(r => r.Name);
        try { Clipboard.SetText(string.Join(Environment.NewLine, names)); } catch { }
    }

    private void Info_Click(object s, RoutedEventArgs e) { if (TestInfo.ToolTip is ToolTip tip) { tip.PlacementTarget = TestInfo; tip.IsOpen = !tip.IsOpen; } }

    private void Manage_Click(object s, RoutedEventArgs e) => ManageRequested?.Invoke();
    private void Test_Click(object s, RoutedEventArgs e) => TestRequested?.Invoke();
}
