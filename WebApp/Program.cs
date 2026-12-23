using System.Net;
using System.Net.Sockets;
using CurrencyRecognitionWeb.Services;
using Microsoft.AspNetCore.HttpOverrides;

static bool IsLoopbackPortFree(int port)
{
    try
    {
        using var listener = new TcpListener(IPAddress.Loopback, port);
        listener.Start();
        listener.Stop();
        return true;
    }
    catch
    {
        return false;
    }
}

var builder = WebApplication.CreateBuilder(args);

var localPfxPath = Path.Combine(builder.Environment.ContentRootPath, "certs", "vnd-vision-ai.pfx");
var hasLocalHttps = string.IsNullOrEmpty(Environment.GetEnvironmentVariable("PORT")) && File.Exists(localPfxPath);
if (hasLocalHttps)
{
    builder.WebHost.ConfigureKestrel(options =>
    {
        options.Listen(IPAddress.Loopback, 5051, lo => lo.UseHttps(localPfxPath, "vndvisionai"));
        options.Listen(IPAddress.Loopback, 5050);

        if (IsLoopbackPortFree(443))
        {
            options.Listen(IPAddress.Loopback, 443, lo => lo.UseHttps(localPfxPath, "vndvisionai"));
        }
        if (IsLoopbackPortFree(80))
        {
            options.Listen(IPAddress.Loopback, 80);
        }
    });
}

builder.Services.AddControllersWithViews();
builder.Services.AddAntiforgery(o => o.HeaderName = "RequestVerificationToken");
builder.Services.Configure<ForwardedHeadersOptions>(options =>
{
    options.ForwardedHeaders = ForwardedHeaders.XForwardedFor | ForwardedHeaders.XForwardedProto;
    options.KnownNetworks.Clear();
    options.KnownProxies.Clear();
});

var aiBaseUrl = builder.Configuration["AIService:BaseUrl"] ?? "http://127.0.0.1:8001/";
if (!aiBaseUrl.EndsWith('/')) aiBaseUrl += "/";
builder.Services.AddHttpClient<AiServiceClient>(c =>
{
    c.BaseAddress = new Uri(aiBaseUrl);
    c.Timeout = TimeSpan.FromSeconds(60);
});
builder.Services.AddScoped<RecognitionService>();
builder.Services.AddHostedService<AiServiceLauncher>();

var app = builder.Build();

app.UseForwardedHeaders();

if (hasLocalHttps)
{
    app.Use(async (ctx, next) =>
    {
        var host = ctx.Request.Host.Host;
        if (!ctx.Request.IsHttps && (host.Equals("vnd-vision.ai", StringComparison.OrdinalIgnoreCase)
                                     || host.Equals("www.vnd-vision.ai", StringComparison.OrdinalIgnoreCase)))
        {
            ctx.Response.Redirect($"https://{host}{ctx.Request.Path}{ctx.Request.QueryString}", permanent: false);
            return;
        }
        await next();
    });
}

if (!app.Environment.IsDevelopment())
{
    app.UseExceptionHandler("/Home/Error");
}

app.UseStaticFiles();
app.UseRouting();

app.MapControllerRoute(
    name: "default",
    pattern: "{controller=Home}/{action=Index}/{id?}");

app.Run();
