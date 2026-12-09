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
    private readonly HttpClient _http = new() { Timeout = TimeSpan.FromSeconds(2) };
    private Process? _process;
    private string? _snapshotPath;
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
                "The DataBridge sidecar has not been packaged. Run the unified Windows build script to create DataBridge\\IMS.DataBridge.exe.", executable);

        string sessionFolder = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "IMS Modern", "DataBridge", "Sessions");
        Directory.CreateDirectory(sessionFolder);
        string sessionId = Guid.NewGuid().ToString("N");
        _snapshotPath = Path.Combine(sessionFolder, $"snapshot-{sessionId}.json");
        await File.WriteAllTextAsync(_snapshotPath, snapshotJson, new UTF8Encoding(false), cancellationToken);

        int port = FindAvailablePort();
        _ticket = Convert.ToHexString(RandomNumberGenerator.GetBytes(32)).ToLowerInvariant();
        var start = new ProcessStartInfo
        {
            FileName = executable,
            WorkingDirectory = sidecarFolder,
            UseShellExecute = false,
            CreateNoWindow = true,
            WindowStyle = ProcessWindowStyle.Hidden
        };
        start.ArgumentList.Add("--server.address=127.0.0.1");
        start.ArgumentList.Add($"--server.port={port}");
        start.ArgumentList.Add("--server.headless=true");
        start.ArgumentList.Add("--server.enableCORS=true");
        start.ArgumentList.Add("--server.enableXsrfProtection=true");
        start.ArgumentList.Add("--server.portFallback=false");
        start.ArgumentList.Add("--server.fileWatcherType=none");
        start.ArgumentList.Add("--browser.gatherUsageStats=false");
        start.Environment["IMSDATABRIDGE_HOSTED"] = "1";
        start.Environment["IMSDATABRIDGE_TICKET"] = _ticket;
        start.Environment["IMSDATABRIDGE_SNAPSHOT"] = _snapshotPath;
        start.Environment["IMSDATABRIDGE_SESSION_ID"] = sessionId;

        _baseUri = new Uri($"http://127.0.0.1:{port}/");
        try
        {
            _process = Process.Start(start) ?? throw new InvalidOperationException("Windows could not start the DataBridge sidecar.");
            await WaitUntilReadyAsync(cancellationToken);
            var launchUri = new Uri(_baseUri, $"?ticket={Uri.EscapeDataString(_ticket)}");
            return launchUri;
        }
        catch
        {
            Stop();
            throw;
        }
    }

    private async Task WaitUntilReadyAsync(CancellationToken cancellationToken)
    {
        if (_baseUri is null || _process is null) throw new InvalidOperationException("DataBridge sidecar is not initialized.");
        var healthUri = new Uri(_baseUri, "_stcore/health");
        DateTime deadline = DateTime.UtcNow.AddSeconds(35);
        Exception? lastError = null;
        while (DateTime.UtcNow < deadline)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (_process.HasExited)
                throw new InvalidOperationException($"DataBridge stopped during startup (exit code {_process.ExitCode}). Check the bundled sidecar and its dependencies.");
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
        throw new TimeoutException("DataBridge did not become ready within 35 seconds. Confirm its bundled Python dependencies are present and retry.", lastError);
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
                try { File.Delete(_snapshotPath); } catch { /* The session snapshot contains only permitted business fields. */ }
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
