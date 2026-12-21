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

// Hỗ trợ HTTPS cục bộ cho https://vnd-vision.ai (khi đã chạy setup_domain.ps1)
// Không kích hoạt khi deploy lên Cloud (Render/Docker đặt biến môi trường PORT)
var localPfxPath = Path.Combine(builder.Environment.ContentRootPath, "certs", "vnd-vision-ai.pfx");
var hasLocalHttps = string.IsNullOrEmpty(Environment.GetEnvironmentVariable("PORT")) && File.Exists(localPfxPath);
if (hasLocalHttps)
{
    builder.WebHost.ConfigureKestrel(options =>
    {
        // Lắng nghe HTTPS 5051 trước để VS Code tự mở thẳng https://vnd-vision.ai
        options.Listen(IPAddress.Loopback, 5051, lo => lo.UseHttps(localPfxPath, "vndvisionai"));
        // Vẫn giữ cổng HTTP 5050 cho localhost:5050 & Cloudflare Tunnel iPhone
        options.Listen(IPAddress.Loopback, 5050);

        // Dự phòng tự lắng nghe trực tiếp cổng 443 & 80 nếu dịch vụ Windows iphlpsvc (portproxy) đang tắt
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

// 1. MVC + Antiforgery cho AJAX (hỗ trợ proxy HTTPS Cloudflare Tunnel trên iPhone)
builder.Services.AddControllersWithViews();
builder.Services.AddAntiforgery(o => o.HeaderName = "RequestVerificationToken");
builder.Services.Configure<ForwardedHeadersOptions>(options =>
{
    options.ForwardedHeaders = ForwardedHeaders.XForwardedFor | ForwardedHeaders.XForwardedProto;
    options.KnownNetworks.Clear();
    options.KnownProxies.Clear();
});

// 2. Typed HttpClient gọi dịch vụ AI Python (FastAPI)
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

// Nếu mở http://vnd-vision.ai khi đã bật chứng chỉ cục bộ -> tự chuyển sang https://vnd-vision.ai để bật được Webcam!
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
