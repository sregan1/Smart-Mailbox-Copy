using Xunit;

namespace SmartMailboxCopy.Tests;

public sealed class GroupCopyTests
{
    private static readonly Guid S = Guid.NewGuid(), T = Guid.NewGuid();

    private static (FakeGraph, string, string) Setup()
    {
        var g = new FakeGraph();
        var tenant = g.Config.Source.Tenant;
        var sid = $"MBX:{S}@{tenant}"; var tid = $"MBX:{T}@{tenant}";
        g.Add(g.Source, sid, "Inbox", "IPF.Note", "", "root", "m1", "m2");
        g.Add(g.Source, sid, "Calendar", "IPF.Appointment", "", "root", "e1");
        g.Add(g.Target, tid, "Inbox", "IPF.Note");
        return (g, sid, tid);
    }

    private static Task<TreeOutcome> Run(FakeGraph g, Guid s, Guid t) =>
        new GroupCopier(g.Config, new TreeOptions { MergeWellKnown = true, AppOnly = true, Fresh = true }, new RunLog())
        { Handler = g, TokenOverride = () => Task.FromResult("token") }.RunAsync(s, t);

    [Fact]
    public async Task Folders_are_matched_by_name_and_the_source_is_only_read()
    {
        var (g, sid, tid) = Setup();
        var o = await Run(g, S, T);
        Assert.Equal((3, 0, 0), (o.Imported, o.Failed, o.CountMismatches));
        Assert.Equal(2, g.Target.Stores[tid].Single(f => f.Name == "Inbox").Items.Count);
        Assert.DoesNotContain(g.Requests, r => r.Method == "POST" && r.Url.Contains(sid) && !r.Url.EndsWith("/exportItems"));
        Assert.DoesNotContain(g.Requests, r => r.Method is "DELETE" or "PATCH" or "PUT");
    }

    [Fact]
    public async Task The_same_group_twice_is_refused()
    {
        var (g, _, _) = Setup();
        await Assert.ThrowsAsync<InvalidOperationException>(() => Run(g, S, S));
        Assert.Empty(g.Requests);
    }
}
