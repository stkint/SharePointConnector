using Microsoft.AspNetCore.Authentication.OpenIdConnect;
using Microsoft.Identity.Web;
using Microsoft.AspNetCore.Authentication.Cookies;
using ScaFlex.SharePointConnector.Services;

var builder = WebApplication.CreateBuilder(args);

// Microsoft Graph : permissions déléguées
var scopes = builder.Configuration
    .GetSection("MicrosoftGraph:Scopes")
    .Get<string[]>()
    ?? new[] { "https://graph.microsoft.com/Files.Read" };

// Authentification Microsoft Entra
builder.Services
    .AddAuthentication(
        OpenIdConnectDefaults.AuthenticationScheme)
    .AddMicrosoftIdentityWebApp(
        builder.Configuration.GetSection("AzureAd"))
    .EnableTokenAcquisitionToCallDownstreamApi(scopes)
    .AddInMemoryTokenCaches();

// POC local : autoriser le cookie de session
// dans une iframe intersite.
builder.Services.Configure<CookieAuthenticationOptions>(
    CookieAuthenticationDefaults.AuthenticationScheme,
    options =>
    {
        options.Cookie.SameSite = SameSiteMode.None;
        options.Cookie.SecurePolicy =
            CookieSecurePolicy.Always;
        options.Cookie.HttpOnly = true;
    });

builder.Services.AddAuthorization();

builder.Services.AddControllersWithViews();

// Client HTTP pour Microsoft Graph
builder.Services.AddHttpClient("MicrosoftGraph", client =>
{
    client.BaseAddress = new Uri(
        builder.Configuration["MicrosoftGraph:BaseUrl"]
        ?? "https://graph.microsoft.com/v1.0/");

    client.Timeout = TimeSpan.FromSeconds(30);
});

builder.Services.AddScoped<SharePointResolver>();

var app = builder.Build();

if (!app.Environment.IsDevelopment())
{
    app.UseHsts();
}

app.UseHttpsRedirection();
app.UseStaticFiles();

app.UseRouting();

app.UseAuthentication();
app.UseAuthorization();

app.MapControllers();

app.MapControllerRoute(
    name: "default",
    pattern: "{controller=Home}/{action=Index}/{id?}");

app.Run();
