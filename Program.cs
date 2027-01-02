using System;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using System.Threading.Tasks;
using System.Threading.RateLimiting;

using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.HttpOverrides;
using Microsoft.AspNetCore.RateLimiting;
using Microsoft.AspNetCore.ResponseCompression;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.FileProviders;
using TMSSYS.MobileApi;
using TMSSYS.MobileApi.Middleware;
using TMSSYS.MobileApi.Security;
using TMSSYS.MobileApi.Services;

// Kestrel doesn't apply App Service settings to web.config as IIS did, so copy them in at startup
var doc = XDocument.Load("web.config");
var changed = false;
var connectionString = Environment.GetEnvironmentVariable("SQLAZURECONNSTR_constr")
    ?? Environment.GetEnvironmentVariable("ConnectionStrings__constr");
Console.WriteLine(connectionString is null
    ? "Startup: SQL connection string 'constr' is not configured."
    : "Startup: SQL connection string 'constr' is configured.");
void Apply(string section, string keyAttr, string key, string valueAttr, string? value)
{
    var e = doc.Root!.Element(section)!.Elements("add").FirstOrDefault(x => (string?)x.Attribute(keyAttr) == key);
    if (e is null || string.IsNullOrEmpty(value) || (string?)e.Attribute(valueAttr) == value) return;
    e.SetAttributeValue(valueAttr, value);
    changed = true;
}
Apply("connectionStrings", "name", "constr", "connectionString",
    Environment.GetEnvironmentVariable("SQLAZURECONNSTR_constr") ?? Environment.GetEnvironmentVariable("ConnectionStrings__constr"));
Apply("appSettings", "key", "TmsLiveGpsToken", "value",
    Environment.GetEnvironmentVariable("APPSETTING_TmsLiveGpsToken") ?? Environment.GetEnvironmentVariable("TmsLiveGpsToken"));
var machineKey = doc.Root!.Element("system.web")?.Element("machineKey");
var envValKey = Environment.GetEnvironmentVariable("ASPNET_MACHINEKEY_VALIDATIONKEY");
var envDecKey = Environment.GetEnvironmentVariable("ASPNET_MACHINEKEY_DECRYPTIONKEY");
if (machineKey is not null && !string.IsNullOrEmpty(envValKey) && (string?)machineKey.Attribute("validationKey") != envValKey)
{
    machineKey.SetAttributeValue("validationKey", envValKey);
    changed = true;
}
if (machineKey is not null && !string.IsNullOrEmpty(envDecKey) && (string?)machineKey.Attribute("decryptionKey") != envDecKey)
{
    machineKey.SetAttributeValue("decryptionKey", envDecKey);
    changed = true;
}
if (changed) doc.Save("web.config");

// Log fatal/unobserved exceptions so Container Apps restart causes appear in logs
AppDomain.CurrentDomain.UnhandledException += (_, eventArgs) =>
{
    Console.Error.WriteLine($"FATAL UnhandledException (terminating={eventArgs.IsTerminating}): {eventArgs.ExceptionObject}");
};
TaskScheduler.UnobservedTaskException += (_, eventArgs) =>
{
    Console.Error.WriteLine($"UnobservedTaskException: {eventArgs.Exception}");
    eventArgs.SetObserved();
};

var builder = WebApplication.CreateBuilder(args);
builder.Services.AddOpenApi();
builder.Services.AddProblemDetails();
builder.Services.AddResponseCompression(options =>
{
    options.EnableForHttps = true;
    options.MimeTypes = ResponseCompressionDefaults.MimeTypes
        .Concat(new[] { "image/svg+xml" });
});
builder.Services.AddExceptionHandler<MobileApiExceptionHandler>();
builder.Services.AddRateLimiter(options =>
{
    options.RejectionStatusCode = StatusCodes.Status429TooManyRequests;
    options.OnRejected = async (context, cancellationToken) =>
    {
        context.HttpContext.Response.ContentType = "application/problem+json";
        await context.HttpContext.Response.WriteAsJsonAsync(
            new { title = "Too many requests", status = StatusCodes.Status429TooManyRequests },
            cancellationToken);
    };
    options.AddPolicy("mobile-login", _ =>
        RateLimitPartition.GetFixedWindowLimiter(
            "mobile-login",
            _ => new FixedWindowRateLimiterOptions
            {
                PermitLimit = 30,
                Window = TimeSpan.FromMinutes(1),
                QueueLimit = 0,
                AutoReplenishment = true
            }));
    options.AddPolicy("mobile-code-admin", _ =>
        RateLimitPartition.GetFixedWindowLimiter(
            "mobile-code-admin",
            _ => new FixedWindowRateLimiterOptions
            {
                PermitLimit = 10,
                Window = TimeSpan.FromMinutes(1),
                QueueLimit = 0,
                AutoReplenishment = true
            }));
});
builder.Services.AddSingleton<IMobileTokenService, MobileTokenService>();
builder.Services.AddScoped<IMobileApiService, MobileApiService>();

var app = builder.Build();
// Container Apps ends TLS at its ingress; without this, secure cookies see plain HTTP
var forwarded = new ForwardedHeadersOptions { ForwardedHeaders = ForwardedHeaders.XForwardedFor | ForwardedHeaders.XForwardedProto };
forwarded.KnownIPNetworks.Clear();
forwarded.KnownProxies.Clear();
app.UseForwardedHeaders(forwarded);
app.UseWhen(
    context => context.Request.Path.StartsWithSegments("/css") ||
               context.Request.Path.StartsWithSegments("/js") ||
               context.Request.Path.StartsWithSegments("/Images"),
    staticAssets => staticAssets.UseResponseCompression());
app.UseRouting();
app.UseRateLimiter();
app.UseWhen(
    context => context.Request.Path.StartsWithSegments("/api") ||
               context.Request.Path.StartsWithSegments("/psdjt197648.txt", StringComparison.OrdinalIgnoreCase),
    api => api.UseExceptionHandler());
app.Use((ctx, next) =>
{
    if (ctx.Request.Path != "/") return next();
    ctx.Response.Redirect("/login.aspx");
    return Task.CompletedTask;
});
foreach (var dir in new[] { "css", "js", "Images" })
    app.UseStaticFiles(new StaticFileOptions
    {
        FileProvider = new PhysicalFileProvider(Path.Combine(app.Environment.ContentRootPath, dir)),
        RequestPath = "/" + dir,
        OnPrepareResponse = context =>
            context.Context.Response.Headers["Cache-Control"] = "public, max-age=300"
    });
app.MapGet("/healthz", () => Results.Ok(new { status = "ok" }));
app.MapMobileApiEndpoints();
if (app.Environment.IsDevelopment())
    app.MapOpenApi();
app.UseWebForms();
app.Run();
