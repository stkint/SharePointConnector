using System.Net.Http.Headers;
using System.Text.Json;

namespace ScaFlex.SharePointConnector.Services;

public class SharePointResolver
{
    private readonly IHttpClientFactory _httpClientFactory;

    public SharePointResolver(
        IHttpClientFactory httpClientFactory)
    {
        _httpClientFactory = httpClientFactory;
    }

    public async Task<(string DriveId, string ItemId)> ResolveAsync(
        string documentUrl,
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
            || !requestUri.IsDefaultPort)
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