using Microsoft.AspNetCore.Authentication;
using Microsoft.AspNetCore.Authentication.Cookies;
using Microsoft.AspNetCore.Authentication.OpenIdConnect;
using Microsoft.AspNetCore.Mvc;
using Microsoft.Identity.Web;

using ScaFlex.SharePointConnector.Services;

var builder = WebApplication.CreateBuilder(args);

// ============================================
// CONFIGURATION
// ============================================

var scopes = builder.Configuration
    .GetSection("MicrosoftGraph:Scopes")
    .Get<string[]>()
    ?? new[] { "https://graph.microsoft.com/Files.Read" };

var tenantSecurity = new TenantSecurityService(builder.Configuration);
builder.Services.AddSingleton(tenantSecurity);

var sessionHours = builder.Configuration
    .GetValue<int>("Security:SessionHours", 8);

// ============================================
// AUTHENTIFICATION MICROSOFT ENTRA
// ============================================

builder.Services
    .AddAuthentication(
        OpenIdConnectDefaults.AuthenticationScheme)
    .AddMicrosoftIdentityWebApp(
        builder.Configuration.GetSection("AzureAd"))
    .EnableTokenAcquisitionToCallDownstreamApi(scopes)
    .AddInMemoryTokenCaches();

// ============================================
// CONTROLE DES TENANTS AUTORISES
// ============================================

builder.Services.PostConfigure<OpenIdConnectOptions>(
    OpenIdConnectDefaults.AuthenticationScheme,
    options =>
    {
        // Conservation du traitement Microsoft.Identity.Web
        var previousHandler =
            options.Events.OnTokenValidated;

        options.Events.OnTokenValidated = async context =>
        {
            if (previousHandler != null)
            {
                await previousHandler(context);
            }

            if (context.Result != null)
                return;

            if (tenantSecurity.GetClient(context.Principal) is null)
            {
                context.Fail(
                    "Ce tenant Microsoft n'est pas autorisé.");
            }
        };
    });

// ============================================
// CONFIGURATION COOKIE
// ============================================

builder.Services.Configure<CookieAuthenticationOptions>(
    CookieAuthenticationDefaults.AuthenticationScheme,
    options =>
    {
        options.Cookie.Name =
            "__Host-ScaFlex.SharePoint.Session";

        options.Cookie.Path = "/";
        options.Cookie.Domain = null;

        options.Cookie.HttpOnly = true;

        options.Cookie.SecurePolicy =
            CookieSecurePolicy.Always;

        // Localhost : iframe intersite
        // Azure : sous-domaines du même site
        options.Cookie.SameSite =
            builder.Environment.IsDevelopment()
                ? SameSiteMode.None
                : SameSiteMode.Lax;

        options.ExpireTimeSpan =
            TimeSpan.FromHours(sessionHours);

        options.SlidingExpiration = false;

        // Vérification également sur les sessions existantes
        var previousHandler =
            options.Events.OnValidatePrincipal;

        options.Events.OnValidatePrincipal = async context =>
        {
            if (previousHandler != null)
            {
                await previousHandler(context);
            }

            if (tenantSecurity.GetClient(context.Principal) is null)
            {
                context.RejectPrincipal();

                await context.HttpContext.SignOutAsync(
                    CookieAuthenticationDefaults
                        .AuthenticationScheme);
            }
        };
    });

// ============================================
// AUTORISATIONS
// ============================================

builder.Services.AddAuthorization();

// Protection CSRF pour les futures opérations POST
builder.Services.AddControllersWithViews(options =>
{
    options.Filters.Add(
        new AutoValidateAntiforgeryTokenAttribute());
});

builder.Services.AddAntiforgery(options =>
{
    options.Cookie.HttpOnly = true;

    options.Cookie.SecurePolicy =
        CookieSecurePolicy.Always;

    options.Cookie.SameSite =
        builder.Environment.IsDevelopment()
            ? SameSiteMode.None
            : SameSiteMode.Lax;

    // Notre propre CSP gère les iframes autorisées.
    options.SuppressXFrameOptionsHeader = true;
});

// ============================================
// CLIENT MICROSOFT GRAPH
// ============================================

builder.Services.AddHttpClient("MicrosoftGraph", client =>
{
    client.BaseAddress = new Uri(
        "https://graph.microsoft.com/v1.0/");

    client.Timeout = TimeSpan.FromSeconds(30);
})
.ConfigurePrimaryHttpMessageHandler(() =>
    new HttpClientHandler
    {
        AllowAutoRedirect = false
    });

// ============================================
// SERVICES
// ============================================

builder.Services.AddScoped<SharePointResolver>();
builder.Services.AddScoped<ListReader>();
builder.Services.AddScoped<ListWriter>();

var app = builder.Build();

// ============================================
// SECURITE HTTPS
// ============================================

if (!app.Environment.IsDevelopment())
{
    app.UseExceptionHandler(errorApp =>
    {
        errorApp.Run(async context =>
        {
            context.Response.StatusCode = 500;

            await context.Response.WriteAsync(
                "Une erreur est survenue.");
        });
    });

    app.UseHsts();
}

app.UseHttpsRedirection();

// ============================================
// EN-TETES DE SECURITE
// ============================================

app.Use(async (context, next) =>
{
    context.Response.OnStarting(() =>
    {
        var headers = context.Response.Headers;

        headers["X-Content-Type-Options"] = "nosniff";

        headers["Referrer-Policy"] = "no-referrer";

        headers["Cache-Control"] = "no-store";

        // Seules les pages d'affichage peuvent être
        // intégrées dans les domaines Sca-Flex autorisés.
        var isDocumentViewer =
            string.Equals(
                context.Request.Path.Value?.TrimEnd('/'),
                "/documents/view",
                StringComparison.OrdinalIgnoreCase);

        var isListViewer = string.Equals(context.Request.Path.Value?.TrimEnd('/'),
            "/lists/view", StringComparison.OrdinalIgnoreCase);

        var ancestors = (isDocumentViewer || isListViewer)
            ? tenantSecurity.GetFrameAncestors(context.User)
            : "'none'";

        headers["Content-Security-Policy"] =
            $"frame-ancestors {ancestors}; " +
            "base-uri 'self'; " +
            "object-src 'none';";

        return Task.CompletedTask;
    });

    await next();
});

app.UseStaticFiles();

app.UseRouting();

app.UseAuthentication();
app.UseAuthorization();

app.MapControllers();

app.MapControllerRoute(
    name: "default",
    pattern: "{controller=Home}/{action=Index}/{id?}");

app.Run();