using System.Windows;
using System.Windows.Controls;
using SmartMailboxCopy.App.Localization;

namespace SmartMailboxCopy.App;

/// <summary>Copies one Microsoft 365 group mailbox into another: looks both up first, then copies only when asked.</summary>
public partial class GroupsDialog : Window
{
    private readonly Func<string, string, CopyConfig> _config;   // source tenant id, target tenant id
    private readonly CancellationTokenSource _cts = new();
    private GroupId? _source, _target;

    public GroupsDialog(Func<string, string, CopyConfig> config)
    {
        InitializeComponent();
        _config = config;
        Closed += (_, _) => _cts.Cancel();
    }

    private void Add(string line) => Dispatcher.BeginInvoke(() => { Output.AppendText(line + Environment.NewLine); Output.ScrollToEnd(); });

    // what was found no longer matches what is typed
    private void Field_Changed(object s, TextChangedEventArgs e) { _source = _target = null; if (CopyButton != null) CopyButton.IsEnabled = false; }

    private void Busy(bool busy) { Fields.IsEnabled = !busy; FindButton.IsEnabled = !busy; CopyButton.IsEnabled = !busy && _source != null && _target != null; }

    private async void Find_Click(object s, RoutedEventArgs e)
    {
        var sg = SourceGroup.Text.Trim(); var tg = TargetGroup.Text.Trim(); var sa = SourceAdmin.Text.Trim(); var ta = TargetAdmin.Text.Trim();
        if (sg == "" || tg == "") return;
        _source = _target = null; Busy(true); Output.Clear();
        try
        {
            var lookup = new GroupLookup();
            lookup.Line += Add;
            var found = await Task.Run(() => lookup.RunAsync(sg, tg, sa, ta, _cts.Token));
            if (found.ModuleMissing) Add(Loc.T("Perm_NoModule", PermissionCopy.InstallCommand));
            else if (found.Source != null && found.Target != null) { _source = found.Source; _target = found.Target; Add(Loc.T("Grp_Found")); }
        }
        catch (OperationCanceledException) { }
        catch (Exception ex) { Add(ex.Message); }
        finally { Busy(false); }
    }

    private async void Copy_Click(object s, RoutedEventArgs e)
    {
        if (_source == null || _target == null) return;
        var source = _source; var target = _target; Busy(true);
        try
        {
            var log = new RunLog();
            log.Entry += (level, text) => { if (level != LogLevel.Debug) Add(text); };
            var config = _config(source.Tenant, target.Tenant);
            // a group normally holds a welcome message already, so items are added alongside what is there
            var options = new TreeOptions { MergeWellKnown = true, AppOnly = true, AllowNonEmpty = true, MaxItems = int.MaxValue };
            var done = await Task.Run(() => new GroupCopier(config, options, log).RunAsync(source.Mailbox, target.Mailbox, _cts.Token));
            Add(Loc.T("Grp_Done", done.Imported, done.Failed, done.CountMismatches));
        }
        catch (OperationCanceledException) { }
        catch (Exception ex) { Add(ex.Message); }
        finally { Busy(false); }
    }
}
