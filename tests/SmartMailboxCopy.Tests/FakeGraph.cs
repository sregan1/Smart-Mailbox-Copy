using System.Net;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;

namespace SmartMailboxCopy.Tests;

public sealed class FakeFolder
{
    public required string Id; public string Parent = "root"; public required string Name; public string Type = "IPF.Note"; public string WellKnown = "";
    public List<string> Items = new();
}

public sealed class FakeMailbox
{
    public required string Upn;
    public string ArchiveId = "";
    public readonly Dictionary<string, List<FakeFolder>> Stores = new();          // import/export mailbox id -> folders
    public readonly Dictionary<string, (string Name, string Parent)> Mail = new(); // mail-API folder id -> name, parent
    public readonly List<JsonObject> Rules = new();
    public string PrimaryId => "MBX-" + Upn.Split('@')[0];
}

/// <summary>Keeps the tests' journals and logs out of the real folder.</summary>
internal static class TestData
{
    [System.Runtime.CompilerServices.ModuleInitializer]
    internal static void Redirect() => Environment.SetEnvironmentVariable("SMARTMAILBOXCOPY_DATA", Path.Combine(Path.GetTempPath(), "SmartMailboxCopy-tests"));
}

/// <summary>A small in-memory Microsoft Graph: just the calls the copier makes. Anything else answers 404 so a surprise call is noticed.</summary>
public sealed class FakeGraph : HttpMessageHandler
{
    public readonly FakeMailbox Source, Target;
    public readonly List<(string Method, string Url)> Requests = new();
    private int _next;

    public FakeGraph()
    {
        var run = Guid.NewGuid().ToString("N")[..8];   // unique addresses, so resume journals never carry over between tests
        Source = Make($"src{run}@a.test"); Target = Make($"tgt{run}@b.test");
    }

    private static FakeMailbox Make(string upn)
    {
        var m = new FakeMailbox { Upn = upn };
        m.Stores[m.PrimaryId] = new();
        m.Mail["msgfolderroot"] = ("root", ""); m.Mail["inbox"] = ("Inbox", "msgfolderroot");
        return m;
    }

    public CopyConfig Config => new(Side(Source.Upn), Side(Target.Upn));
    private static SideConfig Side(string upn) => new("11111111-1111-1111-1111-111111111111", "22222222-2222-2222-2222-222222222222", upn, "22222222-2222-2222-2222-222222222222", "not-a-real-secret");

    public FakeFolder Add(FakeMailbox m, string store, string name, string type, string wellKnown = "", string parent = "root", params string[] items)
    {
        var f = new FakeFolder { Id = $"F{++_next}-{m.Upn.Split('@')[0]}", Name = name, Type = type, WellKnown = wellKnown, Parent = parent, Items = items.ToList() };
        if (!m.Stores.ContainsKey(store)) m.Stores[store] = new();
        m.Stores[store].Add(f);
        return f;
    }

    protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage req, CancellationToken ct)
    {
        var url = req.RequestUri!.ToString();
        var body = req.Content == null ? null : JsonNode.Parse(await req.Content.ReadAsStringAsync(ct));
        lock (Requests)
        {
            Requests.Add((req.Method.Method, url));
            var (status, json) = Route(req.Method.Method, req.RequestUri!, body);
            return new HttpResponseMessage((HttpStatusCode)status) { Content = new StringContent(json?.ToJsonString() ?? "", Encoding.UTF8, "application/json") };
        }
    }

    private static JsonObject Value(IEnumerable<JsonNode> nodes) => new() { ["value"] = new JsonArray(nodes.ToArray()) };

    private JsonObject Folder(FakeMailbox m, string store, FakeFolder f) => new()
    {
        ["id"] = f.Id, ["displayName"] = f.Name, ["type"] = f.Type, ["wellKnownName"] = f.WellKnown, ["parentFolderId"] = f.Parent,
        ["childFolderCount"] = m.Stores[store].Count(x => x.Parent == f.Id)
    };

    private (int, JsonNode?) Route(string method, Uri uri, JsonNode? body)
    {
        var path = Uri.UnescapeDataString(uri.AbsolutePath);
        if (uri.Host == "outlook.office365.com")   // the pre-authenticated import URL
        {
            var store = path.Split('/').Last();
            var folder = new[] { Source, Target }.SelectMany(m => m.Stores.TryGetValue(store, out var l) ? l : new()).First(f => f.Id == (string?)body!["FolderId"]);
            folder.Items.Add((string)body!["Data"]!);
            return (200, new JsonObject());
        }
        path = Regex.Replace(path, "^/(v1.0|beta)", "");

        var admin = Regex.Match(path, "^/admin/exchange/mailboxes/([^/]+)/(.*)$", RegexOptions.IgnoreCase);
        if (admin.Success)
        {
            var store = admin.Groups[1].Value; var rest = admin.Groups[2].Value.Split('/');
            var box = new[] { Source, Target }.First(m => m.Stores.ContainsKey(store));
            var folders = box.Stores[store];
            if (rest[0] == "exportItems") return (200, Value(body!["itemIds"]!.AsArray().Select(i => (JsonNode)new JsonObject { ["itemId"] = (string)i!, ["data"] = "data:" + (string)i! })));
            if (rest[0] == "createImportSession") return (201, new JsonObject { ["importUrl"] = "https://outlook.office365.com/import/" + store, ["expirationDateTime"] = DateTime.UtcNow.AddHours(1).ToString("o") });
            var parent = rest.Length >= 3 ? rest[1] : "root";
            if (rest.Length == 3 && rest[2] == "items")
                return (200, Value(folders.First(f => f.Id == rest[1]).Items.Select(i => (JsonNode)new JsonObject { ["id"] = i, ["type"] = "IPM.Task", ["size"] = 100 })));
            if (method == "POST")
            {
                var made = Add(box, store, (string)body!["displayName"]!, (string)body!["type"]!, parent: parent);
                return (201, Folder(box, store, made));
            }
            return (200, Value(folders.Where(f => f.Parent == parent).Select(f => (JsonNode)Folder(box, store, f))));
        }

        var user = Regex.Match(path, "^/users/([^/]+)(/.*)?$");
        if (!user.Success) return (404, null);
        var mb = user.Groups[1].Value == Source.Upn ? Source : Target; var sub = user.Groups[2].Value;
        if (sub == "") return (200, new JsonObject { ["userPrincipalName"] = mb.Upn });
        if (sub == "/settings/exchange")
            return (200, new JsonObject { ["primaryMailboxId"] = mb.PrimaryId, ["inPlaceArchiveMailboxId"] = mb.ArchiveId });
        if (sub == "/mailFolders/inbox/messageRules")
        {
            if (method == "GET") return (200, Value(mb.Rules.Select(r => r.DeepClone())));
            mb.Rules.Add((JsonObject)body!.DeepClone()); return (201, body!.DeepClone());
        }
        var kids = Regex.Match(sub, "^/mailFolders/([^/]+)/childFolders$");
        if (kids.Success) return (200, Value(mb.Mail.Where(f => f.Value.Parent == kids.Groups[1].Value).Select(f => (JsonNode)new JsonObject { ["id"] = f.Key, ["displayName"] = f.Value.Name })));
        var one = Regex.Match(sub, "^/mailFolders/([^/]+)$");
        if (one.Success && mb.Mail.TryGetValue(one.Groups[1].Value, out var mf))
            return (200, new JsonObject { ["id"] = one.Groups[1].Value, ["displayName"] = mf.Name, ["parentFolderId"] = mf.Parent, ["totalItemCount"] = 0 });
        return (404, null);
    }
}
