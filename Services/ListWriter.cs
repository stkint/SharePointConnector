using System.Net.Http.Headers;
using System.Net.Http.Json;

namespace ScaFlex.SharePointConnector.Services;

public sealed class ListWriteRule
{
    public string TenantId { get; set; } = "";
    public string SiteId { get; set; } = "";
    public string ListId { get; set; } = "";
    public string[] Fields { get; set; } = Array.Empty<string>();
}

public sealed class ListWriter(IConfiguration configuration, IHttpClientFactory factory)
{
    public string[] Fields(AllowedClient tenant, ListTable table)
    {
        var rules = configuration.GetSection("Security:WritableLists").Get<ListWriteRule[]>() ?? Array.Empty<ListWriteRule>();
        return rules.Where(r => string.Equals(r.TenantId, tenant.TenantId, StringComparison.OrdinalIgnoreCase)
                && string.Equals(r.SiteId, table.SiteId, StringComparison.OrdinalIgnoreCase)
                && string.Equals(r.ListId, table.ListId, StringComparison.OrdinalIgnoreCase))
            .SelectMany(r => r.Fields)
            .Intersect(table.Columns.Where(c => c.Choices is { Length: > 0 }).Select(c => c.Name), StringComparer.Ordinal).ToArray();
    }

    public async Task UpdateAsync(AllowedClient tenant, ListTable table, string itemId, string field, string value, string etag, string token, CancellationToken ct)
    {
        if (!Fields(tenant, table).Contains(field, StringComparer.Ordinal) ||
            !table.Columns.Any(c => c.Name == field && c.Choices?.Contains(value, StringComparer.Ordinal) == true) ||
            !table.Rows.Any(r => r.Id == itemId && r.ETag == etag) || table.Truncated || string.IsNullOrWhiteSpace(etag) || etag == "*")
            throw new UnauthorizedAccessException();
        var client = factory.CreateClient("MicrosoftGraph");
        var uri = new Uri(client.BaseAddress!, $"sites/{Uri.EscapeDataString(table.SiteId)}/lists/{Uri.EscapeDataString(table.ListId)}/items/{Uri.EscapeDataString(itemId)}/fields");
        if (uri.Scheme != "https" || uri.Host != "graph.microsoft.com" || !uri.IsDefaultPort || uri.UserInfo.Length != 0 || !uri.AbsolutePath.StartsWith("/v1.0/", StringComparison.Ordinal)) throw new UnauthorizedAccessException();
        using var request = new HttpRequestMessage(HttpMethod.Patch, uri);
        request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
        request.Headers.IfMatch.Add(EntityTagHeaderValue.Parse(etag));
        request.Content = JsonContent.Create(new Dictionary<string, string> { [field] = value });
        using var response = await client.SendAsync(request, ct);
        response.EnsureSuccessStatusCode();
    }
}
