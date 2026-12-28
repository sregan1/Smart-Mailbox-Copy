using System.Diagnostics;
using System.Text;

namespace SmartMailboxCopy;

/// <summary>
/// Copies mailbox and folder permissions by running the shipped Exchange Online PowerShell scripts (Graph cannot set these).
/// Needs the ExchangeOnlineManagement module and an Exchange administrator sign-in for each tenant. Nothing is granted until the caller confirms.
/// </summary>
public sealed class PermissionCopy
{
    private const string ConfirmMark = "::CONFIRM::", NoModuleMark = "::NOMODULE::";
    public const string InstallCommand = "Install-Module ExchangeOnlineManagement -Scope CurrentUser";

    public enum Result { Finished, ModuleMissing, Failed }

    /// <summary>A line of output, for the screen only: it names mailboxes, so it is not logged.</summary>
    public event Action<string>? Line;

    /// <summary>Writes the scripts and the source,target map into the folder. Protected target mailboxes are left out.</summary>
    public static string Prepare(string folder, IEnumerable<MapRow> rows, Func<string, bool> isProtected, IEnumerable<string>? protectedMailboxes = null)
    {
        var use = rows.Where(r => r.Source != "" && r.Target != "" && !isProtected(r.Target)).ToList();
        if (use.Count == 0) throw new InvalidOperationException("There are no mailboxes to copy permissions for.");
        Directory.CreateDirectory(folder);
        foreach (var name in new[] { "Copy-MailboxPermissions.ps1", "Invoke-PermissionCopy.ps1" })
        {
            using var from = typeof(PermissionCopy).Assembly.GetManifestResourceStream(name) ?? throw new InvalidOperationException($"{name} is missing from this build.");
            using var to = File.Create(Path.Combine(folder, name));
            from.CopyTo(to);
        }
        MailboxMap.Save(Path.Combine(folder, "map.csv"), use);
        // the script also compares these with every address each target mailbox has, so an alias cannot slip past
        File.WriteAllLines(Path.Combine(folder, "protected.txt"), protectedMailboxes ?? Array.Empty<string>());
        return Path.Combine(folder, "Invoke-PermissionCopy.ps1");
    }

    /// <param name="confirm">Called once, after the dry run has been shown. True grants the permissions.</param>
    public async Task<Result> RunAsync(string script, string sourceAdmin, string targetAdmin, Func<Task<bool>> confirm, CancellationToken ct)
    {
        var folder = Path.GetDirectoryName(script)!;
        var shell = (Environment.GetEnvironmentVariable("PATH") ?? "").Split(Path.PathSeparator).Any(d => d != "" && File.Exists(Path.Combine(d, "pwsh.exe"))) ? "pwsh.exe" : "powershell.exe";
        var start = new ProcessStartInfo(shell)
        {
            UseShellExecute = false, CreateNoWindow = true, RedirectStandardInput = true, RedirectStandardOutput = true, RedirectStandardError = true,
            WorkingDirectory = folder, StandardOutputEncoding = Encoding.UTF8, StandardErrorEncoding = Encoding.UTF8
        };
        foreach (var a in new[] { "-NoProfile", "-ExecutionPolicy", "RemoteSigned", "-File", script, "-Map", Path.Combine(folder, "map.csv"), "-File", Path.Combine(folder, "permissions.csv") })
            start.ArgumentList.Add(a);
        if (sourceAdmin != "") { start.ArgumentList.Add("-SourceAdmin"); start.ArgumentList.Add(sourceAdmin); }
        if (targetAdmin != "") { start.ArgumentList.Add("-TargetAdmin"); start.ArgumentList.Add(targetAdmin); }

        using var process = Process.Start(start) ?? throw new InvalidOperationException("PowerShell could not be started.");
        using var stop = ct.Register(() => { try { process.Kill(entireProcessTree: true); } catch { } });
        var missing = false;
        async Task Pump(StreamReader from)
        {
            while (await from.ReadLineAsync() is { } text)
            {
                if (text == NoModuleMark) missing = true;
                else if (text == ConfirmMark)
                {
                    var yes = !ct.IsCancellationRequested && await confirm();
                    try { await process.StandardInput.WriteLineAsync(yes ? "YES" : "NO"); process.StandardInput.Close(); } catch (IOException) { }
                }
                else Line?.Invoke(text);
            }
        }
        await Task.WhenAll(Pump(process.StandardOutput), Pump(process.StandardError));
        await process.WaitForExitAsync(CancellationToken.None);
        ct.ThrowIfCancellationRequested();
        return missing ? Result.ModuleMissing : process.ExitCode == 0 ? Result.Finished : Result.Failed;
    }
}
