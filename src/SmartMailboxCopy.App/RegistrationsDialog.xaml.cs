using System.Windows;
using System.Windows.Controls;
using SmartMailboxCopy.App.Localization;

namespace SmartMailboxCopy.App;

public partial class RegistrationsDialog : Window
{
    private readonly AppRegistrationStore _store;
    private bool _loading;

    public RegistrationsDialog(AppRegistrationStore store)
    {
        InitializeComponent();
        _store = store;
        SetupHelp.Text = Loc.T("Reg_SetupHelp");
        var certificates = new List<CertificateChoice> { new("", Loc.T("Reg_CertNone")) };
        certificates.AddRange(Certificates.List().Select(c => new CertificateChoice(c.Thumbprint, $"{c.Name}  ({c.Expires:yyyy-MM-dd}, {c.Thumbprint[..8]}…)")));
        CertBox.ItemsSource = certificates;
        List.ItemsSource = _store.Registrations;
        if (_store.Registrations.Count > 0) List.SelectedIndex = 0;
    }

    private AppRegistration? Current => List.SelectedItem as AppRegistration;

    private void List_SelectionChanged(object s, SelectionChangedEventArgs e)
    {
        _loading = true;
        var r = Current;
        Form.IsEnabled = RemoveButton.IsEnabled = r != null;
        NameBox.Text = r?.Name ?? ""; TenantBox.Text = r?.TenantId ?? ""; ClientBox.Text = r?.ClientId ?? "";
        SecretBox.Password = ""; SecretSaved.Visibility = r?.HasClientSecret == true ? Visibility.Visible : Visibility.Collapsed;
        TestResult.Text = "";
        var list = (List<CertificateChoice>)CertBox.ItemsSource;
        var chosen = r?.CertificateThumbprint ?? "";
        if (chosen != "" && list.All(c => c.Thumbprint != chosen)) { list.Add(new CertificateChoice(chosen, chosen)); CertBox.Items.Refresh(); }   // saved, but not in this PC's store
        CertBox.SelectedItem = list.First(c => c.Thumbprint == chosen);
        _loading = false;
    }

    /// <summary>Signs in with the selected registration (as typed so far, saved or not) and lists the application permissions it was granted. Changes nothing.</summary>
    private async void Test_Click(object s, RoutedEventArgs e)
    {
        if (Current is not { } r) return;
        void Say(string text, string brush) { TestResult.Text = text; TestResult.Foreground = ThemeManager.Brush(brush); }
        if (!Guid.TryParse(r.TenantId, out _) || !Guid.TryParse(r.ClientId, out _)) { Say(Loc.T("Reg_TestNeedIds"), "DangerTextBrush"); return; }
        var secret = r.GetClientSecret();
        if (secret == null) { Say(Loc.T("Reg_TestNeedSecret"), "DangerTextBrush"); return; }
        TestButton.IsEnabled = false; Say(Loc.T("Reg_Testing"), "TextTertiaryBrush");
        try
        {
            var side = new SideConfig(r.TenantId, r.ClientId, "", r.ClientId, secret);
            var log = new RunLog(); log.Hide(secret);
            var dir = new MailboxDirectory(new CopyConfig(side, side), SessionRole.Source, true, log);
            var granted = await Task.Run(() => dir.GetGrantedRolesAsync());
            Say(Loc.T("Reg_TestOk", granted.Count == 0 ? "–" : string.Join(", ", granted)), "SuccessBrush");
        }
        catch (Exception ex) { Say(MainWindow.Friendly(ex.Message), "DangerTextBrush"); }
        finally { TestButton.IsEnabled = true; }
    }

    private void Field_Changed(object s, TextChangedEventArgs e)
    {
        if (_loading || Current is not { } r) return;
        r.Name = NameBox.Text; r.TenantId = TenantBox.Text.Trim(); r.ClientId = ClientBox.Text.Trim();
        List.Items.Refresh();
    }

    private void Secret_Changed(object s, RoutedEventArgs e)
    {
        if (_loading || Current is not { } r || SecretBox.Password == "") return;
        r.SetClientSecret(SecretBox.Password);
        SecretSaved.Visibility = Visibility.Visible;
    }

    private sealed record CertificateChoice(string Thumbprint, string Text);

    private void Cert_Changed(object s, SelectionChangedEventArgs e)
    {
        if (_loading || Current is not { } r) return;
        r.CertificateThumbprint = (CertBox.SelectedItem as CertificateChoice)?.Thumbprint ?? "";
    }

    private void ClearSecret_Click(object s, RoutedEventArgs e)
    {
        if (Current is not { } r) return;
        r.SetClientSecret(null); SecretBox.Password = ""; SecretSaved.Visibility = Visibility.Collapsed;
    }

    private void Add_Click(object s, RoutedEventArgs e)
    {
        var r = new AppRegistration { Name = Loc.T("Reg_New") };
        _store.Registrations.Add(r);
        List.Items.Refresh(); List.SelectedItem = r; NameBox.Focus(); NameBox.SelectAll();
    }

    private void Remove_Click(object s, RoutedEventArgs e)
    {
        if (Current is not { } r) return;
        if (!ThemedMessage.Show(this, Loc.T("Reg_RemoveText", r.DisplayName), Loc.T("Reg_RemoveTitle"), yesNo: true)) return;
        _store.Registrations.Remove(r);
        List.Items.Refresh();
        if (_store.Registrations.Count > 0) List.SelectedIndex = 0; else List_SelectionChanged(this, null!);
    }

    private void Save_Click(object s, RoutedEventArgs e)
    {
        foreach (var r in _store.Registrations)
        {
            if (string.IsNullOrWhiteSpace(r.Name)) { ThemedMessage.Show(this, Loc.T("Reg_NeedName"), Loc.T("Reg_CheckTitle")); return; }
            if (!Guid.TryParse(r.TenantId, out _) || !Guid.TryParse(r.ClientId, out _))
            { ThemedMessage.Show(this, Loc.T("Reg_NeedGuid", r.DisplayName), Loc.T("Reg_CheckTitle")); return; }
        }
        try { _store.Save(); DialogResult = true; }
        catch (Exception ex) { ThemedMessage.Show(this, Loc.T("Reg_SaveFailed", ex.Message), Loc.T("Reg_SaveFailedTitle"), warning: true); }
    }

    private void Cancel_Click(object s, RoutedEventArgs e) => DialogResult = false;
}
