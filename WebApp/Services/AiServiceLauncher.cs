using System.Diagnostics;
using System.Net.Sockets;

namespace CurrencyRecognitionWeb.Services
{
    /// <summary>
    /// Tự động khởi chạy dịch vụ AI Python (FastAPI, cổng 8001) khi WebApp chạy trên máy cục bộ
    /// nếu cổng 8001 chưa được mở sẵn. Nhờ vậy bấm F5 ở bất kỳ cấu hình nào trong VS Code cũng chạy đủ cả AI + Web.
    /// </summary>
    public class AiServiceLauncher : IHostedService, IDisposable
    {
        private readonly IWebHostEnvironment _env;
        private readonly IConfiguration _config;
        private readonly ILogger<AiServiceLauncher> _logger;
        private Process? _proc;

        public AiServiceLauncher(IWebHostEnvironment env, IConfiguration config, ILogger<AiServiceLauncher> logger)
        {
            _env = env;
            _config = config;
            _logger = logger;
        }

        public Task StartAsync(CancellationToken cancellationToken)
        {
            var baseUrl = _config["AIService:BaseUrl"] ?? "http://127.0.0.1:8001/";
            if (!Uri.TryCreate(baseUrl, UriKind.Absolute, out var uri) ||
                !(uri.Host is "127.0.0.1" or "localhost"))
            {
                return Task.CompletedTask;
            }

            if (IsPortOpen(uri.Host, uri.Port))
            {
                _logger.LogInformation("AIService đã chạy sẵn tại {url}.", baseUrl);
                return Task.CompletedTask;
            }

            var aiDir = Path.GetFullPath(Path.Combine(_env.ContentRootPath, "..", "AIService"));
            var py = Path.Combine(aiDir, ".venv", "Scripts", "python.exe");
            if (!File.Exists(py))
            {
                _logger.LogWarning("Không tìm thấy Python venv tại {py}. Hãy chạy AIService thủ công.", py);
                return Task.CompletedTask;
            }

            try
            {
                var psi = new ProcessStartInfo
                {
                    FileName = py,
                    Arguments = $"-m uvicorn main:app --host {uri.Host} --port {uri.Port}",
                    WorkingDirectory = aiDir,
                    UseShellExecute = false,
                    CreateNoWindow = true,
                    RedirectStandardOutput = true,
                    RedirectStandardError = true
                };
                psi.Environment["PYTHONUTF8"] = "1";
                _proc = Process.Start(psi);
                if (_proc != null)
                {
                    _proc.BeginOutputReadLine();
                    _proc.BeginErrorReadLine();
                    _logger.LogInformation("Đã tự động khởi động AIService (PID {pid}) tại {url}.", _proc.Id, baseUrl);
                }
            }
            catch (Exception ex)
            {
                _logger.LogWarning("Không thể tự khởi động AIService: {msg}", ex.Message);
            }
            return Task.CompletedTask;
        }

        public Task StopAsync(CancellationToken cancellationToken)
        {
            StopProcess();
            return Task.CompletedTask;
        }

        public void Dispose() => StopProcess();

        private void StopProcess()
        {
            try
            {
                if (_proc != null && !_proc.HasExited)
                {
                    _proc.Kill(entireProcessTree: true);
                    _proc.Dispose();
                }
            }
            catch { /* ignore */ }
            finally { _proc = null; }
        }

        private static bool IsPortOpen(string host, int port)
        {
            try
            {
                using var client = new TcpClient();
                var ar = client.BeginConnect(host, port, null, null);
                var ok = ar.AsyncWaitHandle.WaitOne(TimeSpan.FromMilliseconds(300));
                if (ok && client.Connected) { client.EndConnect(ar); return true; }
            }
            catch { /* ignore */ }
            return false;
        }
    }
}

