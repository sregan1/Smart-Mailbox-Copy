using System.Diagnostics;
using System.Text;

namespace SmartMailboxCopy;

/// <summary>A group mailbox as Exchange PowerShell reports it.</summary>
public sealed record GroupId(string Tenant, Guid Mailbox);

/// <summary>Finds the source and target groups' mailbox ids by running the shipped read-only Exchange Online PowerShell script (Graph does not report them).</summary>
public sealed class GroupLookup
{
    public sealed record Found(GroupId? Source, GroupId? Target, bool ModuleMissing);

    /// <summary>A line of output, for the screen only.</summary>
    public event Action<string>? Line;

    public async Task<Found> RunAsync(string sourceGroup, string targetGroup, string sourceAdmin, string targetAdmin, CancellationToken ct)
    {
        var script = Path.Combine(Path.GetTempPath(), $"SmartMailboxCopy-groups-{Guid.NewGuid():N}.ps1");
        using (var from = typeof(GroupLookup).Assembly.GetManifestResourceStream("Get-GroupIds.ps1") ?? throw new InvalidOperationException("Get-GroupIds.ps1 is missing from this build."))
        using (var to = File.Create(script)) from.CopyTo(to);
        try
        {
            var shell = (Environment.GetEnvironmentVariable("PATH") ?? "").Split(Path.PathSeparator).Any(d => d != "" && File.Exists(Path.Combine(d, "pwsh.exe"))) ? "pwsh.exe" : "powershell.exe";
            var start = new ProcessStartInfo(shell)
            {
                UseShellExecute = false, CreateNoWindow = true, RedirectStandardOutput = true, RedirectStandardError = true,
                StandardOutputEncoding = Encoding.UTF8, StandardErrorEncoding = Encoding.UTF8
            };
            // values are passed as separate arguments to -File, so nothing in them is run as script
            foreach (var a in new[] { "-NoProfile", "-ExecutionPolicy", "RemoteSigned", "-File", script, "-SourceGroup", sourceGroup, "-TargetGroup", targetGroup })
                start.ArgumentList.Add(a);
            if (sourceAdmin != "") { start.ArgumentList.Add("-SourceAdmin"); start.ArgumentList.Add(sourceAdmin); }
            if (targetAdmin != "") { start.ArgumentList.Add("-TargetAdmin"); start.ArgumentList.Add(targetAdmin); }

            using var process = Process.Start(start) ?? throw new InvalidOperationException("PowerShell could not be started.");
            using var stop = ct.Register(() => { try { process.Kill(entireProcessTree: true); } catch { } });
            GroupId? source = null, target = null; var missing = false;
            async Task Pump(StreamReader from)
            {
                while (await from.ReadLineAsync() is { } text)
                {
                    var p = text.Split("::");
                    if (text == "::NOMODULE::") missing = true;
                    else if (p.Length == 5 && p[1] == "GROUP" && Guid.TryParse(p[4], out var id))
                    {
                        if (p[2] == "source") source = new GroupId(p[3], id); else target = new GroupId(p[3], id);
                    }
                    else Line?.Invoke(text);
                }
            }
            await Task.WhenAll(Pump(process.StandardOutput), Pump(process.StandardError));
            await process.WaitForExitAsync(CancellationToken.None);
            ct.ThrowIfCancellationRequested();
            return new Found(source, target, missing);
        }
        finally { try { File.Delete(script); } catch (IOException) { } }
    }
}
