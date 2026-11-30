using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;

using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;
using Microsoft.Identity.Web;

using ScaFlex.SharePointConnector.Services;

using Microsoft.AspNetCore.Authentication;
using Microsoft.AspNetCore.Authentication.OpenIdConnect;

namespace ScaFlex.SharePointConnector.Controllers;

[Authorize]
[AuthorizeForScopes(
    ScopeKeySection = "MicrosoftGraph:Scopes")]
[Route("documents")]
[ResponseCache(
    NoStore = true,
    Location = ResponseCacheLocation.None)]
public class DocumentsController : Controller
{
    private readonly ITokenAcquisition _tokenAcquisition;
    private readonly IHttpClientFactory _httpClientFactory;
    private readonly string[] _scopes;
    private readonly SharePointResolver _resolver;
    private readonly TenantSecurityService _security;

    public DocumentsController(
    ITokenAcquisition tokenAcquisition,
    IHttpClientFactory httpClientFactory,
    IConfiguration configuration,
    SharePointResolver resolver,
    TenantSecurityService security)
    {
        _tokenAcquisition = tokenAcquisition;
        _httpClientFactory = httpClientFactory;
        _resolver = resolver;
        _security = security;

        _scopes = configuration
            .GetSection("MicrosoftGraph:Scopes")
            .Get<string[]>()
            ?? new[] {
            "https://graph.microsoft.com/Files.Read"
            };
    }

    // =========================================
    // TEST AUTHENTIFICATION
    // =========================================

    [HttpGet("test")]
    public IActionResult Test()
    {
        return Ok(new
        {
            Authenticated =
                User.Identity?.IsAuthenticated,

            User =
                User.Identity?.Name,

            TenantId =
                User.FindFirst("tid")?.Value
                ?? User.FindFirst(
                    "http://schemas.microsoft.com/identity/claims/tenantid"
                )?.Value,

            Message =
                "Connexion Microsoft réussie"
        });
    }

    // =========================================
    // AFFICHAGE DOCUMENT SHAREPOINT
    // =========================================

    [AllowAnonymous]
    [HttpGet("view")]
    public async Task<IActionResult> ViewDocument(
        string? driveId,
        string? itemId,
        string? url,
        CancellationToken cancellationToken)
    {
        // Vérification de la session Microsoft
        if (User.Identity?.IsAuthenticated != true)
        {
            return LoginRequired();
        }

        var allowedClient = _security.GetClient(User);
        if (allowedClient is null)
            return StatusCode(403, "Tenant non autorise.");

        string accessToken;

        try
        {
            accessToken = await _tokenAcquisition
                .GetAccessTokenForUserAsync(_scopes);
        }
        catch (MicrosoftIdentityWebChallengeUserException)
        {
            return LoginRequired();
        }
        catch (Microsoft.Identity.Client.MsalUiRequiredException)
        {
            return LoginRequired();
        }

        // Nouveau mode : résolution automatique
        // de l'adresse SharePoint
        if (!string.IsNullOrWhiteSpace(url))
        {
            try
            {
                var resolved = await _resolver.ResolveAsync(
                    url,
                    allowedClient,
                    accessToken,
                    cancellationToken);

                driveId = resolved.DriveId;
                itemId = resolved.ItemId;
            }
            catch (UnauthorizedAccessException)
            {
                return StatusCode(403, "Ressource SharePoint non autorisee.");
            }
            catch (ArgumentException ex)
            {
                return BadRequest(ex.Message);
            }
            catch (HttpRequestException ex)
            {
                return StatusCode(
                    (int)(ex.StatusCode
                        ?? System.Net.HttpStatusCode.BadGateway),
                    "Impossible de résoudre le document SharePoint.");
            }
        }

        // Compatibilité avec notre fonctionnement précédent
        if (string.IsNullOrWhiteSpace(driveId)
            || string.IsNullOrWhiteSpace(itemId))
        {
            return BadRequest(
                "Renseigner une URL SharePoint " +
                "ou les paramètres DriveId et ItemId.");
        }

        try
        {
            await _resolver.ValidateDocumentAsync(allowedClient, driveId, itemId,
                accessToken, cancellationToken);
        }
        catch (UnauthorizedAccessException)
        {
            return StatusCode(403, "Ressource SharePoint non autorisee.");
        }
        catch (ArgumentException)
        {
            return BadRequest("Identifiant de document invalide.");
        }
        catch (HttpRequestException ex)
        {
            return StatusCode((int)(ex.StatusCode ?? System.Net.HttpStatusCode.BadGateway),
                "Impossible de verifier le document SharePoint.");
        }

        var client =
            _httpClientFactory.CreateClient("MicrosoftGraph");

        // Protection des paramètres d'URL
        var safeDriveId =
            Uri.EscapeDataString(driveId);

        var safeItemId =
            Uri.EscapeDataString(itemId);

        var graphUrl =
    $"drives/{safeDriveId}" +
    $"/items/{safeItemId}/preview";

        using var request =
            new HttpRequestMessage(
                HttpMethod.Post,
                graphUrl);

        request.Headers.Authorization =
            new AuthenticationHeaderValue(
                "Bearer",
                accessToken);

        request.Content = new StringContent(
            "{}",
            Encoding.UTF8,
            "application/json");

        using var response =
            await client.SendAsync(
                request,
                cancellationToken);

        if (!response.IsSuccessStatusCode)
        {
            var message = response.StatusCode switch
            {
                System.Net.HttpStatusCode.Forbidden =>
                    "Vous ne disposez pas des droits nécessaires " +
                    "pour afficher ce document.",

                System.Net.HttpStatusCode.NotFound =>
                    "Le document SharePoint est introuvable.",

                System.Net.HttpStatusCode.Unauthorized =>
                    "Votre autorisation Microsoft a expiré.",

                System.Net.HttpStatusCode.TooManyRequests =>
                    "Microsoft reçoit trop de demandes. " +
                    "Veuillez réessayer ultérieurement.",

                _ =>
                    "Impossible d'afficher le document SharePoint."
            };

            return StatusCode(
                (int)response.StatusCode,
                message);
        }

        var json =
            await response.Content.ReadAsStringAsync(
                cancellationToken);

        using var result =
            JsonDocument.Parse(json);

        if (!result.RootElement.TryGetProperty(
                "getUrl",
                out var previewProperty))
        {
            return BadRequest(
                "Microsoft n'a pas retourné de getUrl.");
        }

        var previewUrl =
            previewProperty.GetString();

        if (string.IsNullOrWhiteSpace(previewUrl))
        {
            return BadRequest(
                "L'URL d'aperçu est vide.");
        }

        // Vérification de l'URL retournée
        if (!_security.IsAllowedSharePointUrl(allowedClient, previewUrl))
        {
            return BadRequest(
                "Domaine d'aperçu non autorisé.");
        }

        Response.Headers["Cache-Control"] = "no-store";
        Response.Headers["Referrer-Policy"] = "no-referrer";

        // Redirection vers l'aperçu officiel Microsoft
        return Redirect(previewUrl);
    }
    // =========================================
    // PAGE DE CONNEXION DANS L'IFRAME
    // =========================================

    private IActionResult LoginRequired()
    {
        return View("LoginRequired");
    }

    // =========================================
    // AUTHENTIFICATION MICROSOFT
    // DANS UNE FENETRE INDEPENDANTE
    // =========================================

    [AllowAnonymous]
    [HttpGet("login")]
    public IActionResult Login()
    {
        var properties = new AuthenticationProperties
        {
            RedirectUri = Url.Action(
                nameof(LoginComplete),
                "Documents")
        };

        return Challenge(
            properties,
            OpenIdConnectDefaults.AuthenticationScheme);
    }

    // =========================================
    // AUTHENTIFICATION TERMINEE
    // =========================================

    [Authorize]
    [HttpGet("login-complete")]
    public IActionResult LoginComplete()
    {
        return View("LoginComplete");
    }
}