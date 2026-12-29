using System.Text.Json;
using System.Text.Json.Nodes;

namespace SmartMailboxCopy;

/// <summary>
/// Copies a mailbox's category list, time zone, language, working hours, date and time formats, Focused Inbox sender choices, and automatic reply
/// texts. Automatic replies are never switched on in the target. Categories and sender choices are only added. The settings values the target had
/// before are listed in the report. Category names, sender addresses and reply texts are never logged.
/// </summary>
internal sealed class SettingsCopier
{
    private const string G = GraphHttp.Graph;
    private readonly GraphHttp _http; private readonly TenantSession _src, _tgt; private readonly RunLog _log;
    private readonly Action<string, string, string, string> _issue;
    private readonly Action<string, string, string, string> _change;

    public SettingsCopier(GraphHttp http, TenantSession src, TenantSession tgt, RunLog log, Action<string, string, string, string> issue, Action<string, string, string, string> change)
    { _http = http; _src = src.Fork(""); _tgt = tgt.Fork(""); _log = log; _issue = issue; _change = change; Guards.ApplySettings(_src, _tgt); }

    /// <summary>Returns the number of parts that could not be copied.</summary>
    public async Task<int> CopyAsync(CancellationToken ct)
    {
        _log.Info("\n=== Categories and mailbox settings");
        var failures = 0;
        foreach (var (name, part) in new (string, Func<Task>)[] { ("Categories", CategoriesAsync), ("Mailbox settings", SettingsAsync), ("Focused Inbox choices", OverridesAsync) })
        {
            ct.ThrowIfCancellationRequested();
            try { await part(); }
            catch (InvalidOperationException ex) when (ex is not RefusalException)
            {
                failures++;
                _log.Error($"{name} were not copied: {ex.Message}");
                _issue("Settings", "", $"{name} not copied", GraphHttp.Truncate(ex.Message, 200));
            }
        }
        return failures;
    }

    private async Task<JsonElement> GetAsync(TenantSession s, string path)
    {
        var (status, json, body) = await _http.JsonAsync(s, HttpMethod.Get, $"{G}{s.Me}/{path}");
        if (status != 200) throw new InvalidOperationException($"reading the {s.Role.ToString().ToLowerInvariant()} failed ({status}){(status == 403 ? ": the app needs the MailboxSettings permission, with admin consent" : $": {GraphHttp.Truncate(body, 200)}")}");
        return json;
    }

    private async Task<bool> PostAsync(string path, object body)
    {
        var (status, _, text) = await _http.JsonAsync(_tgt, HttpMethod.Post, $"{G}{_tgt.Me}/{path}", body, idempotent: false);
        if (status is 200 or 201 or 409) return true;   // 409: it is there already
        _log.Warn($"an entry could not be added to the target ({status}): {GraphHttp.Truncate(text, 150)}");
        return false;
    }

    private async Task CategoriesAsync()
    {
        var have = (await _http.GetAllAsync(_tgt, $"{G}{_tgt.Me}/outlook/masterCategories")).Select(c => Str(c, "displayName")).ToHashSet(StringComparer.OrdinalIgnoreCase);
        int added = 0, lost = 0;
        foreach (var c in await _http.GetAllAsync(_src, $"{G}{_src.Me}/outlook/masterCategories"))
        {
            var name = Str(c, "displayName");
            if (name == "" || !have.Add(name)) continue;
            if (await PostAsync("outlook/masterCategories", new { displayName = name, color = Str(c, "color") is { Length: > 0 } col ? col : "none" })) added++; else lost++;
        }
        _log.Info($"Categories: {added} added, {lost} could not be added; the rest were there already.");
        if (lost > 0) throw new InvalidOperationException($"{lost} categories could not be added");
    }

    private async Task OverridesAsync()
    {
        static string Sender(JsonElement o) => o.TryGetProperty("senderEmailAddress", out var a) ? Str(a, "address") : "";
        var have = (await _http.GetAllAsync(_tgt, $"{G}{_tgt.Me}/inferenceClassification/overrides")).Select(Sender).ToHashSet(StringComparer.OrdinalIgnoreCase);
        int added = 0, lost = 0;
        foreach (var o in await _http.GetAllAsync(_src, $"{G}{_src.Me}/inferenceClassification/overrides"))
        {
            var address = Sender(o);
            if (address == "" || !have.Add(address)) continue;
            _log.Hide(address);
            if (await PostAsync("inferenceClassification/overrides", new { classifyAs = Str(o, "classifyAs"), senderEmailAddress = new { name = Str(o.GetProperty("senderEmailAddress"), "name"), address } })) added++; else lost++;
        }
        _log.Info($"Focused Inbox sender choices: {added} added, {lost} could not be added.");
        if (lost > 0) throw new InvalidOperationException($"{lost} sender choices could not be added");
    }

    private async Task SettingsAsync()
    {
        var from = await GetAsync(_src, "mailboxSettings");
        var to = await GetAsync(_tgt, "mailboxSettings");
        var patch = new JsonObject();
        var changed = new List<(string Name, string Before)>();
        foreach (var name in new[] { "timeZone", "dateFormat", "timeFormat" })
            if (Str(from, name) is { Length: > 0 } v && v != Str(to, name)) { patch[name] = v; changed.Add((name, Str(to, name))); }
        if (Obj(from, "language") is { } lang && Str(lang, "locale") is { Length: > 0 } locale && locale != (Obj(to, "language") is { } tl ? Str(tl, "locale") : ""))
        { patch["language"] = new JsonObject { ["locale"] = locale }; changed.Add(("language", Obj(to, "language") is { } x ? Str(x, "locale") : "")); }
        if (Obj(from, "workingHours") is { } hours && hours.GetRawText() != (Obj(to, "workingHours")?.GetRawText() ?? ""))
        { patch["workingHours"] = JsonNode.Parse(hours.GetRawText()); changed.Add(("workingHours", Obj(to, "workingHours")?.GetRawText() ?? "")); }
        if (Obj(from, "automaticRepliesSetting") is { } auto && (Str(auto, "internalReplyMessage") != "" || Str(auto, "externalReplyMessage") != ""))
        {
            // never switched on; and if the target's replies are on now, they are left exactly as they are
            if (Obj(to, "automaticRepliesSetting") is { } there && Str(there, "status") is not ("" or "disabled"))
                _change("Settings", "", "Not changed", "automatic replies are switched on in the target, so their text was left as it is");
            else
            {
                patch["automaticRepliesSetting"] = new JsonObject
                {
                    ["status"] = "disabled", ["externalAudience"] = Str(auto, "externalAudience") is { Length: > 0 } a ? a : "none",
                    ["internalReplyMessage"] = Str(auto, "internalReplyMessage"), ["externalReplyMessage"] = Str(auto, "externalReplyMessage")
                };
                changed.Add(("automatic reply text (left switched off)", ""));
            }
        }
        if (changed.Count == 0) { _log.Info("Mailbox settings: already the same."); return; }
        var (status, _, body) = await _http.JsonAsync(_tgt, HttpMethod.Patch, $"{G}{_tgt.Me}/mailboxSettings", patch);
        if (status != 200) throw new InvalidOperationException($"the target refused them ({status}): {GraphHttp.Truncate(body, 200)}");
        // the service can accept a new language and keep the old one, so it is read back before being reported as copied
        if (patch["language"]?["locale"]?.GetValue<string>() is { } wanted
            && (Obj(await GetAsync(_tgt, "mailboxSettings"), "language") is not { } now || !Str(now, "locale").Equals(wanted, StringComparison.OrdinalIgnoreCase)))
        {
            changed.RemoveAll(c => c.Name == "language");
            _log.Warn("The language was not changed: the target accepted it but kept the old one.");
            _change("Settings", "", "Not changed", "language: the target accepted it but kept the old one; set it in Outlook");
        }
        if (changed.Count == 0) return;
        foreach (var (name, before) in changed) _change("Settings", "", "Setting changed", before == "" ? $"{name} was copied" : $"{name} was copied; before: {GraphHttp.Truncate(before, 300)}");
        _log.Info($"Mailbox settings copied: {string.Join(", ", changed.Select(c => c.Name))}.");
    }

    private static JsonElement? Obj(JsonElement e, string name) => e.ValueKind == JsonValueKind.Object && e.TryGetProperty(name, out var v) && v.ValueKind == JsonValueKind.Object ? v : null;
    private static string Str(JsonElement e, string name) =>
        e.ValueKind == JsonValueKind.Object && e.TryGetProperty(name, out var v) && v.ValueKind == JsonValueKind.String ? v.GetString() ?? "" : "";
}
