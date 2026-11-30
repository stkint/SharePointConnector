using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;
using Microsoft.Identity.Web;
using ScaFlex.SharePointConnector.Services;

namespace ScaFlex.SharePointConnector.Controllers;

[Authorize]
[Route("lists")]
[ResponseCache(NoStore = true, Location = ResponseCacheLocation.None)]
public sealed class ListsController(ITokenAcquisition tokens, IConfiguration configuration,
    TenantSecurityService security, ListReader reader) : Controller
{
    [AllowAnonymous]
    [HttpGet("view")]
    public async Task<IActionResult> ViewList(string? url, CancellationToken cancellationToken,
        string? mode = null, string? columns = null, string? filterField = null,
        string? filterValue = null, string? labelField = null, string? colorField = null,
        bool showHeader = true, bool showCount = true, int? refresh = null)
    {
        if (!ModelState.IsValid) return BadRequest("Parametres invalides.");
        if (User.Identity?.IsAuthenticated != true) return View("~/Views/Documents/LoginRequired.cshtml");
        var tenant = security.GetClient(User);
        if (tenant is null) return StatusCode(403, "Tenant non autorise.");
        if (string.IsNullOrWhiteSpace(url)) return BadRequest("Renseigner url.");
        if (!security.IsAllowedSharePointUrl(tenant, url)) return StatusCode(403, "Domaine non autorise.");
        if (refresh is not null && (refresh < 60 || refresh > 86400))
            return BadRequest("Refresh : entre 60 et 86400 secondes.");
        var scopes = configuration.GetSection("MicrosoftGraph:Scopes").Get<string[]>() ?? new[] { "https://graph.microsoft.com/Sites.Read.All" };
        try
        {
            var token = await tokens.GetAccessTokenForUserAsync(scopes);
            var model = await reader.ReadAsync(url, tenant, token, cancellationToken);
            var presentation = ListPresentation.Create(model, tenant, mode, columns,
                filterField, filterValue, labelField, colorField, showHeader, showCount, refresh);
            return View("ListTable", presentation);
        }
        catch (MicrosoftIdentityWebChallengeUserException) { return View("~/Views/Documents/LoginRequired.cshtml"); }
        catch (Microsoft.Identity.Client.MsalUiRequiredException) { return View("~/Views/Documents/LoginRequired.cshtml"); }
        catch (UnauthorizedAccessException) { return StatusCode(403, "Ressource non autorisee."); }
        catch (ArgumentException ex) { return BadRequest(ex.Message); }
        catch (HttpRequestException ex) { return StatusCode((int)(ex.StatusCode ?? System.Net.HttpStatusCode.BadGateway), "Lecture SharePoint impossible."); }
    }
}
