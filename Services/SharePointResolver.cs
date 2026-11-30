using System.Net.Http.Headers;
using System.Text.Json;

namespace ScaFlex.SharePointConnector.Services;

public class SharePointResolver
{
    private readonly IHttpClientFactory _httpClientFactory;
    private readonly TenantSecurityService _security;

    public SharePointResolver(
        IHttpClientFactory httpClientFactory, TenantSecurityService security)
    {
        _httpClientFactory = httpClientFactory;
        _security = security;
    }

    public async Task<(string DriveId, string ItemId)> ResolveAsync(
        string documentUrl,
        AllowedClient allowedClient,
        string accessToken,
        CancellationToken cancellationToken)
    {
        // Validation de l'adresse SharePoint
        if (!Uri.TryCreate(documentUrl,
                UriKind.Absolute, out var uri)
            || uri.Scheme != Uri.UriSchemeHttps
            || !uri.Host.EndsWith(".sharepoint.com",
                StringComparison.OrdinalIgnoreCase)
            || !string.IsNullOrEmpty(uri.UserInfo)
            || !uri.IsDefaultPort)
        {
            throw new ArgumentException(
                "Adresse SharePoint non valide.");
        }

        if (!_security.IsAllowedSharePointUrl(allowedClient, documentUrl))
            throw new UnauthorizedAccessException("Domaine SharePoint non autorise.");

        var path = Uri.UnescapeDataString(uri.AbsolutePath);

        var parts = path.Split('/',
            StringSplitOptions.RemoveEmptyEntries);

        // V1 : sites /sites/ et /teams/
        if (parts.Length < 4 ||
            (parts[0] != "sites" && parts[0] != "teams"))
        {
            throw new ArgumentException(
                "Format d'adresse SharePoint non pris en charge.");
        }

        // Les URL Doc.aspx ne sont pas des chemins directs
        if (path.Contains("/_layouts/",
                StringComparison.OrdinalIgnoreCase))
        {
            throw new ArgumentException(
                "Utiliser le chemin direct du fichier SharePoint.");
        }

        var sitePath =
            "/" + Uri.EscapeDataString(parts[0])
            + "/" + Uri.EscapeDataString(parts[1]);

        var client = _httpClientFactory
            .CreateClient("MicrosoftGraph");

        // ========================================
        // 1. RECUPERATION DU SITE
        // ========================================

        using var site = await GetJsonAsync(
            client,
            $"sites/{uri.Host}:{sitePath}?$select=id",
            accessToken,
            cancellationToken);

        var siteId = site.RootElement
            .GetProperty("id").GetString()!;

        // ========================================
        // 2. RECUPERATION DES BIBLIOTHEQUES
        // ========================================

        string? nextUrl =
            $"sites/{Uri.EscapeDataString(siteId)}" +
            "/drives?$select=id,name,webUrl";

        string? driveId = null;
        string? relativePath = null;

        while (nextUrl != null && driveId == null)
        {
            using var drives = await GetJsonAsync(
                client,
                nextUrl,
                accessToken,
                cancellationToken);

            foreach (var drive in drives.RootElement
                         .GetProperty("value")
                         .EnumerateArray())
            {
                var driveUrl = drive
                    .GetProperty("webUrl").GetString();

                if (!Uri.TryCreate(driveUrl,
                        UriKind.Absolute, out var driveUri))
                    continue;

                if (!string.Equals(uri.Host,
                        driveUri.Host,
                        StringComparison.OrdinalIgnoreCase))
                    continue;

                var drivePath = Uri.UnescapeDataString(
                    driveUri.AbsolutePath).TrimEnd('/');

                if (!path.StartsWith(
                        drivePath + "/",
                        StringComparison.OrdinalIgnoreCase))
                    continue;

                driveId = drive.GetProperty("id").GetString();

                relativePath =
                    path[(drivePath.Length + 1)..];

                break;
            }

            nextUrl = drives.RootElement.TryGetProperty(
                "@odata.nextLink", out var next)
                ? next.GetString()
                : null;
        }

        if (driveId == null || relativePath == null)
        {
            throw new ArgumentException(
                "Bibliothèque SharePoint introuvable.");
        }

        // ========================================
        // 3. RECUPERATION DU FICHIER
        // ========================================

        var encodedPath = string.Join("/",
            relativePath.Split('/')
                .Select(Uri.EscapeDataString));

        using var item = await GetJsonAsync(
            client,
            $"drives/{Uri.EscapeDataString(driveId)}" +
            $"/root:/{encodedPath}?$select=id,name,file",
            accessToken,
            cancellationToken);

        if (!item.RootElement.TryGetProperty("file", out _))
        {
            throw new ArgumentException(
                "La ressource sélectionnée n'est pas un fichier.");
        }

        var itemId = item.RootElement
            .GetProperty("id").GetString()!;

        return (driveId, itemId);
    }

    public async Task ValidateDocumentAsync(
        AllowedClient allowedClient, string driveId, string itemId,
        string accessToken, CancellationToken cancellationToken)
    {
        if (!System.Text.RegularExpressions.Regex.IsMatch(driveId, @"\A[A-Za-z0-9_!-]{1,512}\z") ||
            !System.Text.RegularExpressions.Regex.IsMatch(itemId, @"\A[A-Za-z0-9_!-]{1,512}\z"))
            throw new ArgumentException("Identifiant de document invalide.");

        var client = _httpClientFactory.CreateClient("MicrosoftGraph");
        var drivePath = $"drives/{Uri.EscapeDataString(driveId)}";
        using var drive = await GetJsonAsync(client,
            drivePath + "?$select=id,webUrl,driveType", accessToken, cancellationToken);
        var d = drive.RootElement;
        if (d.GetProperty("driveType").GetString() != "documentLibrary" ||
            d.GetProperty("id").GetString() != driveId ||
            !_security.IsAllowedSharePointUrl(allowedClient, d.GetProperty("webUrl").GetString()))
            throw new UnauthorizedAccessException("Bibliotheque non autorisee.");

        using var item = await GetJsonAsync(client,
            drivePath + $"/items/{Uri.EscapeDataString(itemId)}?$select=id,webUrl,file,parentReference,remoteItem",
            accessToken, cancellationToken);
        var i = item.RootElement;
        if (i.GetProperty("id").GetString() != itemId ||
            !i.TryGetProperty("file", out var file) || file.ValueKind != JsonValueKind.Object ||
            (i.TryGetProperty("remoteItem", out var remote) && remote.ValueKind != JsonValueKind.Null) ||
            !i.TryGetProperty("parentReference", out var parent) ||
            !parent.TryGetProperty("driveId", out var parentDrive) || parentDrive.GetString() != driveId ||
            !_security.IsAllowedSharePointUrl(allowedClient, i.GetProperty("webUrl").GetString()))
            throw new UnauthorizedAccessException("Document non autorise.");
    }

    // ========================================
    // APPEL MICROSOFT GRAPH
    // ========================================

    private static async Task<JsonDocument> GetJsonAsync(
        HttpClient client,
        string url,
        string accessToken,
        CancellationToken cancellationToken)
    {
        var requestUri = new Uri(client.BaseAddress!, url);

        // Ne jamais transmettre un jeton Graph
        // à une autre destination.
        if (requestUri.Scheme != Uri.UriSchemeHttps
            || requestUri.Host != "graph.microsoft.com"
            || !requestUri.IsDefaultPort
            || !string.IsNullOrEmpty(requestUri.UserInfo)
            || !requestUri.AbsolutePath.StartsWith("/v1.0/", StringComparison.Ordinal))
        {
            throw new ArgumentException(
                "Destination Graph non autorisée.");
        }

        using var request = new HttpRequestMessage(
            HttpMethod.Get, requestUri);

        request.Headers.Authorization =
            new AuthenticationHeaderValue(
                "Bearer", accessToken);

        using var response = await client.SendAsync(
            request, cancellationToken);

        response.EnsureSuccessStatusCode();

        var json = await response.Content
            .ReadAsStringAsync(cancellationToken);

        return JsonDocument.Parse(json);
    }
}