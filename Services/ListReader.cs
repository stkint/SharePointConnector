using System.Net.Http.Headers;
using System.Text.Json;

namespace ScaFlex.SharePointConnector.Services;

public sealed record ListColumn(string Name, string Label, string Type, string[]? Choices = null);
public sealed record ListRow(string Id, Dictionary<string, string> Fields, string? ETag = null);
public sealed record ListTable(string Title, IReadOnlyList<ListColumn> Columns,
    IReadOnlyList<ListRow> Rows, bool Truncated, string SiteId, string ListId);

public sealed class ListReader(IHttpClientFactory factory, TenantSecurityService security)
{
    private const int MaxRows = 1000;
    private static string? Str(JsonElement e, string key) =>
        e.TryGetProperty(key, out var v) && v.ValueKind == JsonValueKind.String ? v.GetString() : null;
    private static bool Flag(JsonElement e, string key) =>
        e.TryGetProperty(key, out var v) && v.ValueKind == JsonValueKind.True;
    private static string Esc(string s) => Uri.EscapeDataString(s);
    private static string PathOf(Uri u) => Uri.UnescapeDataString(u.AbsolutePath).TrimEnd('/');
    private static string TypeOf(JsonElement c) => new[] {"choice", "text", "number", "currency", "dateTime", "boolean", "personOrGroup", "lookup", "hyperlinkOrPicture", "calculated", "term"}
        .FirstOrDefault(k => c.TryGetProperty(k, out var v) && v.ValueKind == JsonValueKind.Object) ?? "other";
    private static string Format(JsonElement v) => v.ValueKind switch
    {
        JsonValueKind.Null or JsonValueKind.Undefined => "",
        JsonValueKind.String => v.GetString() ?? "",
        JsonValueKind.True => "Oui",
        JsonValueKind.False => "Non",
        JsonValueKind.Array => string.Join(", ", v.EnumerateArray().Select(Format)),
        _ => v.GetRawText()
    };

    public async Task<ListTable> ReadAsync(string url, AllowedClient tenant, string token, CancellationToken ct)
    {
        if (!security.IsAllowedSharePointUrl(tenant, url)) throw new UnauthorizedAccessException();
        var uri = new Uri(url);
        var path = PathOf(uri);
        var parts = path.Split('/', StringSplitOptions.RemoveEmptyEntries);
        // V1: /sites/{site}/Lists/{list} or /teams/{site}/Lists/{list}.
        if (parts.Length < 4 || !(parts[0].Equals("sites", StringComparison.OrdinalIgnoreCase) || parts[0].Equals("teams", StringComparison.OrdinalIgnoreCase)) || !parts[2].Equals("Lists", StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("Utiliser le chemin direct /sites/nom/Lists/nom/AllItems.aspx (ou /teams/).");
        var wantedPath = "/" + string.Join("/", parts.Take(4));
        var client = factory.CreateClient("MicrosoftGraph");
        using var site = await Get(client, $"sites/{uri.Host}:/{Esc(parts[0])}/{Esc(parts[1])}?$select=id,webUrl", token, ct);
        if (!security.IsAllowedSharePointUrl(tenant, Str(site.RootElement, "webUrl"))) throw new UnauthorizedAccessException();
        var siteId = Str(site.RootElement, "id") ?? throw new InvalidOperationException("Site sans identifiant.");
        string? listId = null, title = null;
        await foreach (var list in Pages(client, $"sites/{Esc(siteId)}/lists?$select=id,displayName,webUrl,list", token, ct))
        {
            var listUrl = Str(list, "webUrl");
            if (!security.IsAllowedSharePointUrl(tenant, listUrl)) continue;
            var candidate = new Uri(listUrl!);
            if (!candidate.Host.Equals(uri.Host, StringComparison.OrdinalIgnoreCase) || !PathOf(candidate).Equals(wantedPath, StringComparison.OrdinalIgnoreCase)) continue;
            if (list.TryGetProperty("list", out var info) && Flag(info, "hidden")) continue;
            listId = Str(list, "id"); title = Str(list, "displayName"); break;
        }
        if (listId is null) throw new ArgumentException("Liste introuvable ou inaccessible.");
        var prefix = $"sites/{Esc(siteId)}/lists/{Esc(listId)}";
        var columns = new List<ListColumn>();
        await foreach (var c in Pages(client, prefix + "/columns", token, ct))
        {
            var name = Str(c, "name");
            if (string.IsNullOrWhiteSpace(name) || Flag(c, "hidden") || Flag(c, "isSealed")) continue;
            string[]? choices = null;
            if (!Flag(c, "readOnly") && c.TryGetProperty("choice", out var choice) &&
                choice.ValueKind == JsonValueKind.Object &&
                Str(choice, "displayAs") is "dropDownMenu" or "radioButtons" &&
                choice.TryGetProperty("choices", out var opts) && opts.ValueKind == JsonValueKind.Array)
                choices = opts.EnumerateArray().Where(v => v.ValueKind == JsonValueKind.String)
                    .Select(v => v.GetString()!).Where(v => !string.IsNullOrEmpty(v)).ToArray();
            columns.Add(new(name, Str(c, "displayName") ?? name, TypeOf(c), choices));
        }
        var rows = new List<ListRow>();
        bool truncated = false;
        await foreach (var item in Pages(client, prefix + "/items?$expand=fields&$top=100", token, ct))
        {
            if (rows.Count >= MaxRows) { truncated = true; break; }
            var fields = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            if (item.TryGetProperty("fields", out var values) && values.ValueKind == JsonValueKind.Object)
                foreach (var c in columns)
                    if (values.TryGetProperty(c.Name, out var v)) fields[c.Name] = Format(v);
            rows.Add(new(Str(item, "id") ?? "", fields, Str(item, "eTag") ?? Str(item, "@odata.etag")));
        }
        return new(title ?? parts[3], columns, rows, truncated, siteId, listId);
    }

    private static async IAsyncEnumerable<JsonElement> Pages(HttpClient client, string first, string token,
        [System.Runtime.CompilerServices.EnumeratorCancellation] CancellationToken ct)
    {
        string? next = first;
        var seen = new HashSet<string>(StringComparer.Ordinal);
        while (next is not null)
        {
            if (!seen.Add(next) || seen.Count > 200) throw new InvalidOperationException("Pagination Graph excessive.");
            using var page = await Get(client, next, token, ct);
            foreach (var element in page.RootElement.GetProperty("value").EnumerateArray()) yield return element.Clone();
            next = Str(page.RootElement, "@odata.nextLink");
        }
    }

    private static async Task<JsonDocument> Get(HttpClient client, string path, string token, CancellationToken ct)
    {
        var uri = new Uri(client.BaseAddress!, path);
        if (uri.Scheme != "https" || uri.Host != "graph.microsoft.com" || !uri.IsDefaultPort || uri.UserInfo.Length != 0 || !uri.AbsolutePath.StartsWith("/v1.0/", StringComparison.Ordinal))
            throw new InvalidOperationException("Destination Graph non autorisee.");
        using var req = new HttpRequestMessage(HttpMethod.Get, uri);
        req.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
        using var response = await client.SendAsync(req, ct);
        response.EnsureSuccessStatusCode();
        return JsonDocument.Parse(await response.Content.ReadAsStringAsync(ct));
    }
}
