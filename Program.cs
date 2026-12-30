using System;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using System.Threading.Tasks;

using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.HttpOverrides;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using System.Xml.Linq;
using Microsoft.AspNetCore.HttpOverrides;
using Microsoft.Extensions.FileProviders;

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
if (changed) doc.Save("web.config");

var app = WebApplication.CreateBuilder(args).Build();
// Container Apps ends TLS at its ingress; without this, secure cookies see plain HTTP
var forwarded = new ForwardedHeadersOptions { ForwardedHeaders = ForwardedHeaders.XForwardedFor | ForwardedHeaders.XForwardedProto };
forwarded.KnownIPNetworks.Clear();
forwarded.KnownProxies.Clear();
app.UseForwardedHeaders(forwarded);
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
        RequestPath = "/" + dir
    });
app.UseWebForms();
app.Run();
