using System.Text.Json.Nodes;
using Xunit;

namespace SmartMailboxCopy.Tests;

public sealed class CopyTests
{
    private static Task<TreeOutcome> Run(FakeGraph g, TreeOptions o) =>
        new TreeCopier(g.Config, o, new RunLog()) { Handler = g, TokenOverride = () => Task.FromResult("token") }.RunAsync();

    private static TreeOptions Merge(bool other = false, bool archive = false, bool rules = false, bool fresh = false) =>
        new() { MergeWellKnown = true, AppOnly = true, Verify = false, IncludeOther = other, IncludeArchive = archive, IncludeRules = rules, Fresh = fresh };

    /// <summary>The source may only be read: GETs, plus exportItems (which reads). And nothing anywhere is changed or deleted.</summary>
    private static void AssertSafe(FakeGraph g)
    {
        Assert.DoesNotContain(g.Requests, r => r.Method is "DELETE" or "PATCH" or "PUT");
        Assert.DoesNotContain(g.Requests, r => r.Method == "POST" && (r.Url.Contains(g.Source.Upn) || r.Url.Contains(g.Source.PrimaryId) || r.Url.Contains("MBX-arch-src")) && !r.Url.EndsWith("/exportItems"));
    }

    // ---- tasks, notes, journal ----

    private static FakeGraph WithTasks()
    {
        var g = new FakeGraph(); var s = g.Source.PrimaryId;
        var tasks = g.Add(g.Source, s, "Tasks", "IPF.Task", "tasks", "root", "t1", "t2");
        g.Add(g.Source, s, "Project tasks", "IPF.Task", "", tasks.Id, "t3");
        g.Add(g.Source, s, "Notes", "IPF.StickyNote", "notes", "root", "n1");
        g.Add(g.Source, s, "Journal", "IPF.Journal", "journal", "root", "j1");
        g.Add(g.Target, g.Target.PrimaryId, "Tasks", "IPF.Task", "tasks");
        return g;
    }

    [Fact]
    public async Task Tasks_notes_and_journal_go_into_folders_of_the_same_type()
    {
        var g = WithTasks();
        var o = await Run(g, Merge(other: true));
        Assert.Equal((5, 0, 0), (o.Imported, o.Failed, o.CountMismatches));
        var t = g.Target.Stores[g.Target.PrimaryId];
        Assert.Single(t, f => f.Name == "Tasks");                                    // the existing default folder is reused
        Assert.Equal(2, t.Single(f => f.Name == "Tasks").Items.Count);
        var child = t.Single(f => f.Name == "Project tasks");
        Assert.Equal(("IPF.Task", t.Single(f => f.Name == "Tasks").Id), (child.Type, child.Parent));
        Assert.Equal("IPF.StickyNote", t.Single(f => f.Name == "Notes").Type);
        Assert.Equal("IPF.Journal", t.Single(f => f.Name == "Journal").Type);
        AssertSafe(g);
    }

    [Fact]
    public async Task A_second_run_copies_nothing_again()
    {
        var g = WithTasks();
        await Run(g, Merge(other: true));
        var again = await Run(g, Merge(other: true));
        Assert.Equal((0, 5), (again.Imported, again.AlreadyDone));
        Assert.Equal(5, g.Target.Stores[g.Target.PrimaryId].Sum(f => f.Items.Count));
    }

    [Fact]
    public async Task Without_the_option_they_are_left_out()
    {
        var g = WithTasks();
        var o = await Run(g, Merge());
        Assert.Equal(0, o.Imported);
        Assert.Single(g.Target.Stores[g.Target.PrimaryId]);
    }

    [Fact]
    public async Task They_need_merge_mode()
    {
        var g = WithTasks();
        await Assert.ThrowsAsync<InvalidOperationException>(() => Run(g, new TreeOptions { TargetContainer = "X", IncludeOther = true, AppOnly = true }));
        Assert.Empty(g.Requests);
    }

    // ---- archive ----

    private static FakeGraph WithArchive(bool targetHasArchive = true)
    {
        var g = new FakeGraph();
        g.Source.ArchiveId = "MBX-arch-src"; g.Source.Stores[g.Source.ArchiveId] = new();
        var a = g.Add(g.Source, g.Source.ArchiveId, "Old mail", "IPF.Note", "", "root", "a1", "a2");
        g.Add(g.Source, g.Source.ArchiveId, "2019", "IPF.Note", "", a.Id, "a3");
        if (targetHasArchive) { g.Target.ArchiveId = "MBX-arch-tgt"; g.Target.Stores[g.Target.ArchiveId] = new(); }
        return g;
    }

    [Fact]
    public async Task The_archive_goes_into_the_target_archive()
    {
        var g = WithArchive();
        var o = await Run(g, Merge(archive: true));
        Assert.Equal((3, 0, 0), (o.Imported, o.Failed, o.CountMismatches));
        var t = g.Target.Stores[g.Target.ArchiveId];
        Assert.Equal(t.Single(f => f.Name == "Old mail").Id, t.Single(f => f.Name == "2019").Parent);
        Assert.Equal(3, t.Sum(f => f.Items.Count));
        Assert.Empty(g.Target.Stores[g.Target.PrimaryId]);                             // nothing lands in the primary mailbox
        Assert.Contains(g.Requests, r => r.Url.Contains("/beta/admin/exchange/mailboxes/MBX-arch-src/exportItems"));
        AssertSafe(g);
        Assert.Equal(0, (await Run(g, Merge(archive: true))).Imported);                // resume
    }

    [Fact]
    public async Task A_target_without_an_archive_is_reported_not_silently_skipped()
    {
        var g = WithArchive(targetHasArchive: false);
        var o = await Run(g, Merge(archive: true));
        Assert.Equal((0, 1), (o.Imported, o.CountMismatches));
        Assert.Contains(o.Issues!, i => i.What == "Archive not copied");
    }

    [Fact]
    public async Task Existing_archive_items_stop_a_fresh_run()
    {
        var g = WithArchive();
        g.Add(g.Target, g.Target.ArchiveId, "Old mail", "IPF.Note", "", "root", "already");
        var o = await Run(g, Merge(archive: true));
        Assert.Equal(0, o.Imported);
        Assert.Contains(o.Issues!, i => i.What == "Archive not copied");
    }

    // ---- mail rules ----

    private static JsonObject Rule(string name, JsonObject actions, bool readOnly = false) =>
        new() { ["id"] = name, ["displayName"] = name, ["sequence"] = 1, ["isEnabled"] = true, ["isReadOnly"] = readOnly, ["conditions"] = new JsonObject { ["subjectContains"] = new JsonArray("x") }, ["actions"] = actions };

    [Fact]
    public async Task Rules_are_created_switched_off_with_folders_mapped()
    {
        var g = new FakeGraph();
        g.Source.Mail["sf"] = ("Invoices", "inbox"); g.Target.Mail["tf"] = ("Invoices", "inbox");
        g.Source.Rules.Add(Rule("move", new JsonObject { ["moveToFolder"] = "sf", ["stopProcessingRules"] = true }));
        g.Source.Rules.Add(Rule("forward", new JsonObject { ["forwardTo"] = new JsonArray(new JsonObject { ["emailAddress"] = new JsonObject { ["address"] = "x@a.test" } }) }));
        var o = await Run(g, Merge(rules: true));
        Assert.Equal(2, g.Target.Rules.Count);
        Assert.All(g.Target.Rules, r => Assert.False((bool)r["isEnabled"]!));
        Assert.Equal("tf", (string)g.Target.Rules[0]["actions"]!["moveToFolder"]!);
        Assert.Contains(o.Issues!, i => i.What == "Rule 2 forwards mail");
        Assert.Equal(0, o.CountMismatches);
        AssertSafe(g);
    }

    [Fact]
    public async Task Rules_that_cannot_be_recreated_are_reported_and_existing_ones_are_left_alone()
    {
        var g = new FakeGraph();
        g.Source.Mail["sf"] = ("Missing in target", "inbox");
        g.Source.Rules.Add(Rule("lost folder", new JsonObject { ["moveToFolder"] = "sf" }));
        g.Source.Rules.Add(Rule("locked", new JsonObject { ["delete"] = true }, readOnly: true));
        g.Source.Rules.Add(Rule("there", new JsonObject { ["delete"] = true }));
        g.Target.Rules.Add(Rule("there", new JsonObject { ["markAsRead"] = true }));
        var o = await Run(g, Merge(rules: true));
        Assert.Single(g.Target.Rules);
        Assert.True((bool)g.Target.Rules[0]["actions"]!["markAsRead"]!);
        Assert.Equal(2, o.CountMismatches);
    }

    [Fact]
    public async Task Rules_in_container_mode_point_inside_the_container()
    {
        var g = new FakeGraph();
        g.Source.Mail["sf"] = ("Invoices", "inbox");
        g.Target.Mail["c"] = ("Moved", "msgfolderroot"); g.Target.Mail["ci"] = ("Inbox", "c"); g.Target.Mail["cf"] = ("Invoices", "ci");
        g.Source.Rules.Add(Rule("move", new JsonObject { ["moveToFolder"] = "sf" }));
        var copier = new RulesCopier(new GraphHttp(new RunLog(), g), Session(g, SessionRole.Source), Session(g, SessionRole.Target), new RunLog(), (_, _, _, _) => { });
        Assert.Equal(0, await copier.CopyAsync("Moved", default));
        Assert.Equal("cf", (string)g.Target.Rules[0]["actions"]!["moveToFolder"]!);
    }

    private static TenantSession Session(FakeGraph g, SessionRole role) =>
        new(role, role == SessionRole.Source ? g.Config.Source : g.Config.Target, true, new RunLog()) { TokenOverride = () => Task.FromResult("token") };

    // ---- guards ----

    [Fact]
    public async Task The_guards_refuse_writes_to_the_source_and_changes_to_the_target()
    {
        var g = new FakeGraph();
        var http = new GraphHttp(new RunLog(), g);
        var src = Session(g, SessionRole.Source); var tgt = Session(g, SessionRole.Target);
        Guards.ApplyRules(src, tgt);
        await Assert.ThrowsAsync<InvalidOperationException>(() => http.SendAsync(src, HttpMethod.Post, $"{GraphHttp.Graph}{src.Me}/mailFolders/inbox/messageRules"));
        await Assert.ThrowsAsync<InvalidOperationException>(() => http.SendAsync(tgt, HttpMethod.Delete, $"{GraphHttp.Graph}{tgt.Me}/mailFolders/inbox/messageRules/1"));
        var a = src.Fork("MBX-a", "https://graph.microsoft.com/beta"); var b = tgt.Fork("MBX-b", "https://graph.microsoft.com/beta");
        Guards.ApplyArchive(a, new SourceScope(), b, new TargetScope());
        await Assert.ThrowsAsync<InvalidOperationException>(() => http.SendAsync(a, HttpMethod.Post, "https://graph.microsoft.com/beta/admin/exchange/mailboxes/MBX-a/createImportSession"));
        await Assert.ThrowsAsync<InvalidOperationException>(() => http.SendAsync(b, HttpMethod.Delete, "https://graph.microsoft.com/beta/admin/exchange/mailboxes/MBX-b/folders/1"));
        Assert.Empty(g.Requests);
    }
}
