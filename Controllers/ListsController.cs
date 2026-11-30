using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;
using Microsoft.Identity.Web;
using ScaFlex.SharePointConnector.Services;

namespace ScaFlex.SharePointConnector.Controllers;

[Authorize]
[Route("lists")]
[ResponseCache(NoStore = true, Location = ResponseCacheLocation.None)]
public sealed class ListsController(ITokenAcquisition tokens, IConfiguration configuration,
    TenantSecurityService security, ListReader reader, ListWriter writer) : Controller
{
    [AllowAnonymous]
    [HttpGet("view")]
    public async Task<IActionResult> ViewList(string? url, CancellationToken cancellationToken,
        string? mode = null, string? columns = null, string? filterField = null,
        string? filterValue = null, string? labelField = null, string? colorField = null,
        bool showHeader = true, bool showCount = true, int? refresh = null, bool editable = false, string? editableFields = null)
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
            if (editable && !model.Truncated)
            {
                var allowed = writer.Fields(tenant, model);
                var requested = (editableFields ?? "").Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
                presentation = presentation with { EditableFields = allowed.Intersect(requested, StringComparer.OrdinalIgnoreCase).ToArray(), ListUrl = url, Refresh = null };
            }
            return View("ListTable", presentation);
        }
        catch (MicrosoftIdentityWebChallengeUserException) { return View("~/Views/Documents/LoginRequired.cshtml"); }
        catch (Microsoft.Identity.Client.MsalUiRequiredException) { return View("~/Views/Documents/LoginRequired.cshtml"); }
        catch (UnauthorizedAccessException) { return StatusCode(403, "Ressource non autorisee."); }
        catch (ArgumentException ex) { return BadRequest(ex.Message); }
        catch (HttpRequestException ex) { return StatusCode((int)(ex.StatusCode ?? System.Net.HttpStatusCode.BadGateway), "Lecture SharePoint impossible."); }
    }
    [HttpPost("update")]
    public async Task<IActionResult> Update([FromForm] string url, [FromForm] string itemId,
        [FromForm] string field, [FromForm] string value, [FromForm] string etag,
        CancellationToken cancellationToken)
    {
        if (!ModelState.IsValid || string.IsNullOrWhiteSpace(etag) || string.IsNullOrWhiteSpace(itemId)) return BadRequest("Parametres invalides.");
        var tenant = security.GetClient(User);
        if (tenant is null || !security.IsAllowedSharePointUrl(tenant, url)) return StatusCode(403, "Ressource non autorisee.");
        try
        {
            var scopes = configuration.GetSection("MicrosoftGraph:Scopes").Get<string[]>() ?? new[] { "https://graph.microsoft.com/Sites.Read.All" };
            var readToken = await tokens.GetAccessTokenForUserAsync(scopes);
            var model = await reader.ReadAsync(url, tenant, readToken, cancellationToken);
            var col = model.Columns.FirstOrDefault(c => c.Name == field);
            if (model.Truncated || col?.Choices is null || !writer.Fields(tenant, model).Contains(field, StringComparer.Ordinal))
                return StatusCode(403, "Champ non autorise.");
            if (!col.Choices.Contains(value, StringComparer.Ordinal)) return BadRequest("Valeur non autorisee.");
            var row = model.Rows.FirstOrDefault(r => r.Id == itemId);
            if (row is null) return NotFound("Ligne introuvable.");
            if (row.ETag is null || row.ETag != etag) return StatusCode(412, "La ligne a change. Actualisez la page.");
            var writeToken = await tokens.GetAccessTokenForUserAsync(new[] { "https://graph.microsoft.com/Lists.SelectedOperations.Selected" });
            await writer.UpdateAsync(tenant, model, itemId, field, value, etag, writeToken, cancellationToken);
            return Ok(new { success = true });
        }
        catch (MicrosoftIdentityWebChallengeUserException) { return StatusCode(403, "Autorisation Microsoft manquante. Reconnectez-vous apres consentement."); }
        catch (Microsoft.Identity.Client.MsalUiRequiredException) { return StatusCode(403, "Reconnectez-vous a Microsoft."); }
        catch (UnauthorizedAccessException) { return StatusCode(403, "Ressource non autorisee."); }
        catch (ArgumentException) { return BadRequest("Parametres invalides."); }
        catch (HttpRequestException ex) { return StatusCode((int)(ex.StatusCode ?? System.Net.HttpStatusCode.BadGateway), "Ecriture SharePoint refusee ou indisponible."); }
    }
}
