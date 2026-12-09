using System.Diagnostics;
using System.Net;
using System.Net.Http;
using System.Net.Sockets;
using System.Security.Cryptography;
using System.Text;

namespace IMS.Modern;

/// <summary>
/// Starts the packaged DataBridge sidecar on loopback and gives it a read-only
/// business-data snapshot plus a one-launch ticket. The sidecar never receives
/// a live Excel COM object or direct SQLite connection string.
/// </summary>
internal sealed class DataBridgeHost : IDisposable
{
    private readonly HttpClient _http = new() { Timeout = TimeSpan.FromSeconds(3) };
    private readonly object _logLock = new();
    private Process? _process;
    private string? _snapshotPath;
    private string? _diagnosticLogPath;
    private Uri? _baseUri;
    private string? _ticket;

    public bool IsRunning => _process is { HasExited: false };

    public bool IsTrustedNavigation(string rawUri)
    {
        if (_baseUri is null || !Uri.TryCreate(rawUri, UriKind.Absolute, out var uri)) return false;
        return uri.Scheme == Uri.UriSchemeHttp &&
               uri.Host.Equals(IPAddress.Loopback.ToString(), StringComparison.OrdinalIgnoreCase) &&
               uri.Port == _baseUri.Port &&
               string.IsNullOrEmpty(uri.UserInfo);
    }

    public async Task<Uri> StartAsync(string snapshotJson, CancellationToken cancellationToken = default)
    {
        Stop();

        string sidecarFolder = Path.Combine(AppContext.BaseDirectory, "DataBridge");
        string executable = Path.Combine(sidecarFolder, "IMS.DataBridge.exe");
        if (!File.Exists(executable))
            throw new FileNotFoundException(
                "The DataBridge sidecar has not been packaged. Rebuild with the unified Windows build script; expected DataBridge\\IMS.DataBridge.exe beside IMS.Modern.exe.", executable);

        string localRoot = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "IMS Modern");
        string sessionFolder = Path.Combine(localRoot, "DataBridge", "Sessions");
        string logFolder = Path.Combine(localRoot, "Logs");
        Directory.CreateDirectory(sessionFolder);
        Directory.CreateDirectory(logFolder);

        string sessionId = Guid.NewGuid().ToString("N");
        _snapshotPath = Path.Combine(sessionFolder, $"snapshot-{sessionId}.json");
        _diagnosticLogPath = Path.Combine(logFolder, $"DataBridge-startup-{DateTime.Now:yyyyMMdd-HHmmss}-{sessionId[..8]}.log");
        await File.WriteAllTextAsync(_snapshotPath, snapshotJson, new UTF8Encoding(false), cancellationToken);
        AppendDiagnostic($"Starting DataBridge sidecar. App={executable}");
        AppendDiagnostic($"Working directory={sidecarFolder}");
        AppendDiagnostic($"Snapshot bytes={Encoding.UTF8.GetByteCount(snapshotJson)}; session={sessionId}");

        int port = FindAvailablePort();
        _ticket = Convert.ToHexString(RandomNumberGenerator.GetBytes(32)).ToLowerInvariant();
        var start = new ProcessStartInfo
        {
            FileName = executable,
            WorkingDirectory = sidecarFolder,
            UseShellExecute = false,
            CreateNoWindow = true,
            WindowStyle = ProcessWindowStyle.Hidden,
            RedirectStandardOutput = true,
            RedirectStandardError = true
        };

        // Use Streamlit's documented environment-variable configuration instead
        // of CLI flags. This avoids Click option-order/version differences and
        // intentionally omits the unsupported server.portFallback flag.
        start.Environment["STREAMLIT_SERVER_ADDRESS"] = "127.0.0.1";
        start.Environment["STREAMLIT_SERVER_PORT"] = port.ToString();
        start.Environment["STREAMLIT_SERVER_HEADLESS"] = "true";
        start.Environment["STREAMLIT_SERVER_ENABLE_CORS"] = "true";
        start.Environment["STREAMLIT_SERVER_ENABLE_XSRF_PROTECTION"] = "true";
        start.Environment["STREAMLIT_SERVER_FILE_WATCHER_TYPE"] = "none";
        start.Environment["STREAMLIT_BROWSER_GATHER_USAGE_STATS"] = "false";
        start.Environment["PYTHONUNBUFFERED"] = "1";
        start.Environment["PYTHONFAULTHANDLER"] = "1";
        start.Environment["STREAMLIT_GLOBAL_DEVELOPMENT_MODE"] = "false";

        start.Environment["IMSDATABRIDGE_HOSTED"] = "1";
        start.Environment["IMSDATABRIDGE_TICKET"] = _ticket;
        start.Environment["IMSDATABRIDGE_SNAPSHOT"] = _snapshotPath;
        start.Environment["IMSDATABRIDGE_SESSION_ID"] = sessionId;

        _baseUri = new Uri($"http://127.0.0.1:{port}/");
        try
        {
            _process = new Process { StartInfo = start, EnableRaisingEvents = true };
            _process.OutputDataReceived += (_, e) => { if (!string.IsNullOrWhiteSpace(e.Data)) AppendDiagnostic("[stdout] " + e.Data); };
            _process.ErrorDataReceived += (_, e) => { if (!string.IsNullOrWhiteSpace(e.Data)) AppendDiagnostic("[stderr] " + e.Data); };
            if (!_process.Start()) throw new InvalidOperationException("Windows refused to start the DataBridge sidecar.");
            _process.BeginOutputReadLine();
            _process.BeginErrorReadLine();
            AppendDiagnostic($"Process started. PID={_process.Id}; loopback port={port}");

            await WaitUntilReadyAsync(cancellationToken);
            var launchUri = new Uri(_baseUri, $"?ticket={Uri.EscapeDataString(_ticket)}");
            AppendDiagnostic("DataBridge health endpoint is ready.");
            return launchUri;
        }
        catch (Exception ex)
        {
            AppendDiagnostic("Startup failure: " + ex);
            string detail = ReadDiagnosticTail();
            Stop();
            string logInfo = string.IsNullOrWhiteSpace(_diagnosticLogPath) ? "" : $"\nDiagnostic log: {_diagnosticLogPath}";
            if (!string.IsNullOrWhiteSpace(detail))
                throw new InvalidOperationException($"DataBridge could not start. {ex.Message}\n\nLast startup output:\n{detail}{logInfo}", ex);
            throw;
        }
    }

    private async Task WaitUntilReadyAsync(CancellationToken cancellationToken)
    {
        if (_baseUri is null || _process is null) throw new InvalidOperationException("DataBridge sidecar is not initialized.");
        var healthUri = new Uri(_baseUri, "_stcore/health");
        DateTime deadline = DateTime.UtcNow.AddSeconds(60);
        Exception? lastError = null;
        while (DateTime.UtcNow < deadline)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (_process.HasExited)
            {
                AppendDiagnostic($"Sidecar exited during startup. ExitCode={_process.ExitCode}");
                throw new InvalidOperationException($"DataBridge sidecar exited with code {_process.ExitCode}.");
            }
            try
            {
                using var response = await _http.GetAsync(healthUri, cancellationToken);
                if (response.IsSuccessStatusCode) return;
                lastError = new HttpRequestException($"DataBridge health endpoint returned {(int)response.StatusCode}.");
            }
            catch (Exception ex) when (ex is HttpRequestException or TaskCanceledException)
            {
                lastError = ex;
            }
            await Task.Delay(300, cancellationToken);
        }
        AppendDiagnostic("Timed out waiting for DataBridge health endpoint. Last error=" + lastError);
        throw new TimeoutException("DataBridge did not become ready within 60 seconds. See the startup log for the sidecar output.", lastError);
    }

    private void AppendDiagnostic(string message)
    {
        if (string.IsNullOrWhiteSpace(_diagnosticLogPath)) return;
        try
        {
            lock (_logLock)
                File.AppendAllText(_diagnosticLogPath, $"{DateTime.Now:O} {message}{Environment.NewLine}", new UTF8Encoding(false));
        }
        catch { /* Diagnostics must never prevent IMS itself from continuing or closing. */ }
    }

    private string ReadDiagnosticTail()
    {
        try
        {
            if (string.IsNullOrWhiteSpace(_diagnosticLogPath) || !File.Exists(_diagnosticLogPath)) return "";
            string[] lines = File.ReadAllLines(_diagnosticLogPath);
            string tail = string.Join(Environment.NewLine, lines.TakeLast(24));
            return tail.Length > 6000 ? tail[^6000..] : tail;
        }
        catch { return "Unable to read the DataBridge startup log."; }
    }

    private static int FindAvailablePort()
    {
        using var listener = new TcpListener(IPAddress.Loopback, 0);
        listener.Start();
        return ((IPEndPoint)listener.LocalEndpoint).Port;
    }

    public void Stop()
    {
        try
        {
            if (_process is not null)
            {
                try
                {
                    if (!_process.HasExited)
                    {
                        _process.Kill(entireProcessTree: true);
                        _process.WaitForExit(3000);
                    }
                }
                catch { /* Shutdown must continue even if the child has already exited. */ }
                _process.Dispose();
                _process = null;
            }
        }
        finally
        {
            if (!string.IsNullOrWhiteSpace(_snapshotPath))
            {
                try { File.Delete(_snapshotPath); } catch { /* Session snapshot contains only permitted business fields. */ }
                _snapshotPath = null;
            }
            _baseUri = null;
            _ticket = null;
        }
    }

    public void Dispose()
    {
        Stop();
        _http.Dispose();
    }
}
