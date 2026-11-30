using System.Security.Claims;

namespace ScaFlex.SharePointConnector.Services;

public sealed class AllowedClient
{
    public string Name { get; set; } = "";
    public string TenantId { get; set; } = "";
    public string[] SharePointHosts { get; set; } = Array.Empty<string>();
    public string[] AllowedFrameAncestors { get; set; } = Array.Empty<string>();
}

public sealed class TenantSecurityService
{
    private readonly Dictionary<Guid, AllowedClient> _clients = new();

    public TenantSecurityService(IConfiguration configuration)
    {
        var clients = configuration.GetSection("Security:AllowedClients")
            .Get<AllowedClient[]>() ?? Array.Empty<AllowedClient>();
        var hosts = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var origins = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var client in clients)
        {
            if (!Guid.TryParse(client.TenantId, out var tenantId) || tenantId == Guid.Empty ||
                client.SharePointHosts.Length == 0 || client.AllowedFrameAncestors.Length == 0 ||
                !_clients.TryAdd(tenantId, client))
                throw new InvalidOperationException("Configuration tenant invalide ou dupliquee.");
            foreach (var host in client.SharePointHosts)
            {
                if (Uri.CheckHostName(host) != UriHostNameType.Dns ||
                    !host.EndsWith(".sharepoint.com", StringComparison.OrdinalIgnoreCase) ||
                    !hosts.Add(host))
                    throw new InvalidOperationException("Domaine SharePoint invalide ou duplique.");
            }
            foreach (var origin in client.AllowedFrameAncestors)
            {
                if (!Uri.TryCreate(origin, UriKind.Absolute, out var uri) ||
                    uri.Scheme != Uri.UriSchemeHttps || !uri.IsDefaultPort ||
                    uri.UserInfo.Length != 0 || Uri.CheckHostName(uri.Host) != UriHostNameType.Dns ||
                    !string.Equals(origin, uri.GetLeftPart(UriPartial.Authority), StringComparison.Ordinal) ||
                    !origins.Add(origin))
                    throw new InvalidOperationException("Origine iframe invalide ou dupliquee.");
            }
        }
        if (_clients.Count == 0)
            throw new InvalidOperationException("Aucun tenant autorise configure.");
    }

    public AllowedClient? GetClient(ClaimsPrincipal? principal)
    {
        var tid = principal?.FindFirst("tid")?.Value ?? principal?.FindFirst(
            "http://schemas.microsoft.com/identity/claims/tenantid")?.Value;
        return Guid.TryParse(tid, out var id) && _clients.TryGetValue(id, out var client)
            ? client : null;
    }

    public bool IsAllowedSharePointUrl(AllowedClient client, string? url) =>
        Uri.TryCreate(url, UriKind.Absolute, out var uri) &&
        uri.Scheme == Uri.UriSchemeHttps && uri.IsDefaultPort &&
        string.IsNullOrEmpty(uri.UserInfo) &&
        client.SharePointHosts.Contains(uri.Host, StringComparer.OrdinalIgnoreCase);

    public string GetFrameAncestors(ClaimsPrincipal principal)
    {
        if (principal.Identity?.IsAuthenticated == true)
        {
            var client = GetClient(principal);
            return client is null ? "'none'" : string.Join(" ", client.AllowedFrameAncestors);
        }
        // Before login, the tenant is not yet known.
        return string.Join(" ", _clients.Values.SelectMany(c => c.AllowedFrameAncestors).Distinct());
    }
}
