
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
        var clients = configuration
            .GetSection("Security:AllowedClients")
            .Get<AllowedClient[]>()
            ?? Array.Empty<AllowedClient>();

        var hosts = new HashSet<string>(
            StringComparer.OrdinalIgnoreCase);

        foreach (var client in clients)
        {
            // Identification du client

            if (!Guid.TryParse(client.TenantId, out var tenantId) ||
                tenantId == Guid.Empty)
            {
                throw new InvalidOperationException(
                    $"Client '{client.Name}' : TenantId invalide.");
            }

            // Unicite du tenant

            if (!_clients.TryAdd(tenantId, client))
            {
                throw new InvalidOperationException(
                    $"Client '{client.Name}' : TenantId duplique.");
            }

            // Domaines SharePoint

            if (client.SharePointHosts.Length == 0)
            {
                throw new InvalidOperationException(
                    $"Client '{client.Name}' : aucun domaine SharePoint configure.");
            }

            foreach (var host in client.SharePointHosts)
            {
                if (Uri.CheckHostName(host) != UriHostNameType.Dns ||
                    !host.EndsWith(
                        ".sharepoint.com",
                        StringComparison.OrdinalIgnoreCase))
                {
                    throw new InvalidOperationException(
                        $"Client '{client.Name}' : domaine SharePoint invalide : '{host}'.");
                }

                if (!hosts.Add(host))
                {
                    throw new InvalidOperationException(
                        $"Client '{client.Name}' : domaine SharePoint duplique : '{host}'.");
                }
            }

            // Origines iframe

            if (client.AllowedFrameAncestors.Length == 0)
            {
                throw new InvalidOperationException(
                    $"Client '{client.Name}' : aucune origine iframe configuree.");
            }

            foreach (var origin in client.AllowedFrameAncestors)
            {
                if (!Uri.TryCreate(origin, UriKind.Absolute, out var uri) ||
                    uri.Scheme != Uri.UriSchemeHttps ||
                    !uri.IsDefaultPort ||
                    uri.UserInfo.Length != 0 ||
                    Uri.CheckHostName(uri.Host) != UriHostNameType.Dns ||
                    !string.Equals(
                        origin,
                        uri.GetLeftPart(UriPartial.Authority),
                        StringComparison.Ordinal))
                {
                    throw new InvalidOperationException(
                        $"Client '{client.Name}' : origine iframe invalide : '{origin}'.");
                }
            }

            // Journal de demarrage

            Console.WriteLine(
                $"[TenantSecurity] Client '{client.Name}' charge : " +
                $"{client.SharePointHosts.Length} domaine(s) SharePoint, " +
                $"{client.AllowedFrameAncestors.Length} origine(s) iframe.");
        }

        if (_clients.Count == 0)
        {
            throw new InvalidOperationException(
                "Aucun tenant autorise configure.");
        }

        Console.WriteLine(
            $"[TenantSecurity] Initialisation OK : {_clients.Count} tenant(s).");
    }

    public AllowedClient? GetClient(ClaimsPrincipal? principal)
    {
        var tid = principal?.FindFirst("tid")?.Value
            ?? principal?.FindFirst(
                "http://schemas.microsoft.com/identity/claims/tenantid")?.Value;

        return Guid.TryParse(tid, out var id) &&
               _clients.TryGetValue(id, out var client)
            ? client
            : null;
    }

    public bool IsAllowedSharePointUrl(
        AllowedClient client,
        string? url) =>
        Uri.TryCreate(url, UriKind.Absolute, out var uri) &&
        uri.Scheme == Uri.UriSchemeHttps &&
        uri.IsDefaultPort &&
        string.IsNullOrEmpty(uri.UserInfo) &&
        client.SharePointHosts.Contains(
            uri.Host,
            StringComparer.OrdinalIgnoreCase);

    public string GetFrameAncestors(ClaimsPrincipal principal)
    {
        if (principal.Identity?.IsAuthenticated == true)
        {
            var client = GetClient(principal);

            return client is null
                ? "'none'"
                : string.Join(
                    " ",
                    client.AllowedFrameAncestors
                        .Distinct(StringComparer.OrdinalIgnoreCase));
        }

        return string.Join(
            " ",
            _clients.Values
                .SelectMany(c => c.AllowedFrameAncestors)
                .Distinct(StringComparer.OrdinalIgnoreCase));
    }
}
