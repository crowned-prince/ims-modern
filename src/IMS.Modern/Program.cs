using System.Runtime.InteropServices;

namespace IMS.Modern;

internal static class Program
{
    [STAThread]
    private static void Main()
    {
        ApplicationConfiguration.Initialize();
        Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException);
        Application.ThreadException += (_, e) => MessageBox.Show(
            $"IMS Modern encountered an unexpected error.\n\n{e.Exception.Message}",
            "IMS Modern", MessageBoxButtons.OK, MessageBoxIcon.Error);
        AppDomain.CurrentDomain.UnhandledException += (_, e) => MessageBox.Show(
            $"IMS Modern encountered a fatal error.\n\n{e.ExceptionObject}",
            "IMS Modern", MessageBoxButtons.OK, MessageBoxIcon.Error);

        try
        {
            using var form = new MainForm();
            Application.Run(form);
        }
        catch (COMException ex)
        {
            MessageBox.Show(
                "The Windows WebView2 or Excel COM component could not be initialized.\n\n" + ex.Message,
                "IMS Modern - Startup", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        catch (Exception ex)
        {
            MessageBox.Show(ex.ToString(), "IMS Modern - Startup", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }
}
