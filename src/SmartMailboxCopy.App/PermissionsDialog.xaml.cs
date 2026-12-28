using System.IO;
using System.Windows;
using SmartMailboxCopy.App.Localization;

namespace SmartMailboxCopy.App;

/// <summary>Copies mailbox permissions for the matched mailboxes: shows what would be granted, then grants only when asked.</summary>
public partial class PermissionsDialog : Window
{
    private readonly IReadOnlyList<MapRow> _rows; private readonly Func<string, bool> _isProtected; private readonly IReadOnlyList<string> _protected;
    private CancellationTokenSource? _cts; private TaskCompletionSource<bool>? _answer;

    public PermissionsDialog(IReadOnlyList<MapRow> rows, Func<string, bool> isProtected, IReadOnlyList<string> protectedMailboxes)
    {
        InitializeComponent();
        _rows = rows; _isProtected = isProtected; _protected = protectedMailboxes;
        Closed += (_, _) => { _answer?.TrySetResult(false); _cts?.Cancel(); };
    }

    private void Add(string line) => Dispatcher.BeginInvoke(() => { Output.AppendText(line + Environment.NewLine); Output.ScrollToEnd(); });

    private async void Start_Click(object s, RoutedEventArgs e)
    {
        StartButton.IsEnabled = false; Output.Clear();
        _cts = new CancellationTokenSource();
        var folder = Path.Combine(Path.GetTempPath(), "SmartMailboxCopy-permissions-" + Guid.NewGuid().ToString("N"));
        try
        {
            var script = PermissionCopy.Prepare(folder, _rows, _isProtected, _protected);
            var run = new PermissionCopy();
            run.Line += Add;
            var source = SourceAdmin.Text.Trim(); var target = TargetAdmin.Text.Trim(); var token = _cts.Token;
            var result = await Task.Run(() => run.RunAsync(script, source, target, () =>
            {
                _answer = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
                Dispatcher.BeginInvoke(() => GrantButton.IsEnabled = true);
                return _answer.Task;
            }, token));
            if (result == PermissionCopy.Result.ModuleMissing) Add(Loc.T("Perm_NoModule", PermissionCopy.InstallCommand));
        }
        catch (OperationCanceledException) { }
        catch (Exception ex) { Add(ex.Message); }
        finally
        {
            // the map and the exported list hold addresses: remove them
            try { if (Directory.Exists(folder)) Directory.Delete(folder, true); } catch (IOException) { }
            GrantButton.IsEnabled = false; StartButton.IsEnabled = true;
        }
    }

    private void Grant_Click(object s, RoutedEventArgs e)
    {
        GrantButton.IsEnabled = false;
        _answer?.TrySetResult(true);
    }
}
