using IMS.Modern.Data;
using IMS.Modern.Services;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;
using System.Text.Json;

namespace IMS.Modern;

public sealed class MainForm : Form
{
    private readonly WebView2 _web = new() { Dock = DockStyle.Fill };
    private readonly ImsApplication _application = new();
    private readonly DataBridgeHost _dataBridge = new();
    private bool _ready;

    public MainForm()
    {
        Text = "IMS Modern | Inventory Management";
        StartPosition = FormStartPosition.CenterScreen;
        MinimumSize = new Size(980, 650);
        Size = new Size(1440, 900);
        BackColor = Color.FromArgb(10, 15, 25);
        Controls.Add(_web);
        Shown += async (_, _) => await InitializeWebViewAsync();
        FormClosing += (_, _) =>
        {
            _dataBridge.Dispose();
            _application.Dispose();
        };
    }

    private async Task InitializeWebViewAsync()
    {
        try
        {
            string userData = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "IMS Modern", "WebView2");
            Directory.CreateDirectory(userData);
            string fixedRuntime = Path.Combine(AppContext.BaseDirectory, "WebView2Runtime");
            string? browserExecutableFolder = File.Exists(Path.Combine(fixedRuntime, "msedgewebview2.exe"))
                ? fixedRuntime
                : null;
            // Complete portable releases use the app-local Fixed Version runtime.
            // Developer builds may use an installed Evergreen runtime as a fallback.
            var environment = await CoreWebView2Environment.CreateAsync(browserExecutableFolder, userData);
            await _web.EnsureCoreWebView2Async(environment);
            var core = _web.CoreWebView2;
            core.Settings.AreDevToolsEnabled = false;
            core.Settings.AreDefaultContextMenusEnabled = false;
            core.Settings.IsStatusBarEnabled = false;
            core.Settings.AreBrowserAcceleratorKeysEnabled = false;
            core.Settings.IsGeneralAutofillEnabled = false;
            core.Settings.IsPasswordAutosaveEnabled = false;
            core.SetVirtualHostNameToFolderMapping("ims.local", Path.Combine(AppContext.BaseDirectory, "Frontend"), CoreWebView2HostResourceAccessKind.DenyCors);
            core.NavigationStarting += (_, e) =>
            {
                if (IsTrustedSource(e.Uri))
                {
                    // The DataBridge return link restores the IMS frontend and ends
                    // the ticketed sidecar session.
                    if (_dataBridge.IsRunning) _dataBridge.Stop();
                    return;
                }
                if (!_dataBridge.IsTrustedNavigation(e.Uri)) e.Cancel = true;
            };
            core.WebMessageReceived += async (_, e) =>
            {
                if (!IsTrustedSource(e.Source) || e.WebMessageAsJson.Length > 1_048_576) return;
                await HandleMessageAsync(e.WebMessageAsJson);
            };
            core.ProcessFailed += (_, e) => MessageBox.Show(
                $"The embedded UI process stopped ({e.ProcessFailedKind}). Restart IMS Modern. No database action should be assumed to have completed.",
                "IMS Modern", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            _web.Source = new Uri("https://ims.local/index.html");
            _ready = true;
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "IMS Modern could not start its interface.\n\n" +
                "For a portable build, keep the WebView2Runtime folder beside IMS.Modern.exe. " +
                "For a development build, make sure the Microsoft Edge WebView2 Evergreen Runtime is available.\n\n" + ex.Message,
                "IMS Modern - WebView2", MessageBoxButtons.OK, MessageBoxIcon.Error);
            Close();
        }
    }

    private static bool IsTrustedSource(string source)
    {
        return Uri.TryCreate(source, UriKind.Absolute, out var uri) &&
               uri.Scheme.Equals(Uri.UriSchemeHttps, StringComparison.OrdinalIgnoreCase) &&
               uri.Host.Equals("ims.local", StringComparison.OrdinalIgnoreCase) &&
               uri.Port == 443 && string.IsNullOrEmpty(uri.UserInfo);
    }

    private async Task HandleMessageAsync(string rawJson)
    {
        if (!_ready) return;
        string id = "";
        try
        {
            using var document = JsonDocument.Parse(rawJson);
            var root = document.RootElement;
            id = root.TryGetProperty("id", out var idElement) ? idElement.GetString() ?? "" : "";
            string action = root.TryGetProperty("action", out var actionElement) ? actionElement.GetString() ?? "" : "";
            JsonElement payload = root.TryGetProperty("payload", out var payloadElement) ? payloadElement : default;
            object data;
            switch (action)
            {
                case "connection.chooseExcel":
                    data = ChooseExcelWorkbook();
                    break;
                case "connection.chooseSqlite":
                    data = ChooseSqliteDatabase();
                    break;
                case "connection.defaultSqlite":
                    data = UseDefaultSqlite();
                    break;
                case "databridge.open":
                    await OpenDataBridgeAsync(id);
                    return;
                default:
                    data = _application.Handle(action, payload);
                    break;
            }
            Send(new { id, ok = true, data });
        }
        catch (OperationCanceledException)
        {
            Send(new { id, ok = false, cancelled = true, error = "Selection cancelled." });
        }
        catch (Exception ex)
        {
            Send(new { id, ok = false, error = SafeMessage(ex) });
        }
        await Task.CompletedTask;
    }

    private async Task OpenDataBridgeAsync(string requestId)
    {
        string snapshot = _application.CreateDataBridgeSnapshotJson();
        if (System.Text.Encoding.UTF8.GetByteCount(snapshot) > 32 * 1024 * 1024)
            throw new InvalidOperationException("The connected IMS data is too large for the DataBridge in-app snapshot (32 MB maximum). Use a smaller filtered dataset in DataBridge's normal import workflow instead.");
        Uri launchUri = await _dataBridge.StartAsync(snapshot);
        Send(new { id = requestId, ok = true, data = new { opened = true } });
        // Let WebView2 deliver the response to the pending UI request before navigation.
        await Task.Delay(120);
        if (_web.CoreWebView2 is not null) _web.CoreWebView2.Navigate(launchUri.ToString());
    }

    private object ChooseExcelWorkbook()
    {
        using var dialog = new OpenFileDialog
        {
            Title = "Connect to your existing IMS Excel workbook",
            Filter = "IMS macro-enabled workbook (*.xlsm)|*.xlsm",
            CheckFileExists = true,
            Multiselect = false
        };
        if (dialog.ShowDialog(this) != DialogResult.OK) throw new OperationCanceledException();
        _application.Connect(new ExcelComStore(dialog.FileName));
        return _application.Status();
    }

    private object ChooseSqliteDatabase()
    {
        string defaultFolder = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "IMS Modern", "Data");
        Directory.CreateDirectory(defaultFolder);
        using var dialog = new OpenFileDialog
        {
            Title = "Create or open a local IMS database",
            Filter = "IMS local database (*.db)|*.db|SQLite database (*.sqlite)|*.sqlite|All files (*.*)|*.*",
            InitialDirectory = defaultFolder,
            FileName = "IMS-Local.db",
            CheckFileExists = false,
            Multiselect = false
        };
        if (dialog.ShowDialog(this) != DialogResult.OK) throw new OperationCanceledException();
        _application.Connect(new SqliteStore(dialog.FileName));
        return _application.Status();
    }

    private object UseDefaultSqlite()
    {
        string folder = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "IMS Modern", "Data");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, "IMS-Local.db");
        _application.Connect(new SqliteStore(path));
        return _application.Status();
    }

    private void Send(object response)
    {
        if (_web.CoreWebView2 is null) return;
        string json = JsonSerializer.Serialize(response, new JsonSerializerOptions { PropertyNamingPolicy = JsonNamingPolicy.CamelCase });
        _web.CoreWebView2.PostWebMessageAsJson(json);
    }

    private static string SafeMessage(Exception exception)
    {
        if (exception is UnauthorizedAccessException) return exception.Message;
        if (exception is IOException || exception is InvalidDataException || exception is InvalidOperationException || exception is ArgumentException)
            return exception.Message;
        return "The action could not be completed. " + exception.Message;
    }
}
