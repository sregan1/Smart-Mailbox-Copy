using Xunit;

namespace SmartMailboxCopy.Tests;

public sealed class PermissionCopyTests
{
    private static readonly MapRow[] Rows = { new("a@a.test", "a@b.test"), new("p@a.test", "real@b.test") };

    [Fact]
    public void Prepare_ships_the_scripts_and_leaves_out_protected_targets()
    {
        var dir = Directory.CreateTempSubdirectory().FullName;
        var script = PermissionCopy.Prepare(dir, Rows, t => t == "real@b.test");
        Assert.Contains("Connect-ExchangeOnline", File.ReadAllText(script));
        Assert.True(File.Exists(Path.Combine(dir, "Copy-MailboxPermissions.ps1")));
        Assert.DoesNotContain("real@b.test", File.ReadAllText(Path.Combine(dir, "map.csv")));
        Directory.Delete(dir, true);
    }

    [Theory]
    [InlineData(true, "answer:YES")]
    [InlineData(false, "answer:NO")]
    public async Task The_answer_reaches_the_script(bool grant, string expected)
    {
        var dir = Directory.CreateTempSubdirectory().FullName;
        var script = Path.Combine(dir, "stub.ps1");
        File.WriteAllText(script, "param($Map,$File)\nWrite-Host 'preview'\nWrite-Host '::CONFIRM::'\nWrite-Host \"answer:$([Console]::In.ReadLine())\"");
        var run = new PermissionCopy(); var lines = new List<string>();
        run.Line += l => { lock (lines) lines.Add(l); };
        var result = await run.RunAsync(script, "", "", () => Task.FromResult(grant), default);
        Assert.Equal(PermissionCopy.Result.Finished, result);
        Assert.Equal(new[] { "preview", expected }, lines);
        Directory.Delete(dir, true);
    }
}
