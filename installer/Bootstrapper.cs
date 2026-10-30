using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Windows.Forms;

internal static class Bootstrapper
{
    [STAThread]
    private static int Main()
    {
        string stage = Path.Combine(Path.GetTempPath(), "JunaeWorshipInstaller-" + Guid.NewGuid().ToString("N"));
        try {
            Directory.CreateDirectory(stage);
            foreach (string name in new[] { "Install.ps1", "Payload.zip" }) {
                using (Stream input = Assembly.GetExecutingAssembly().GetManifestResourceStream(name))
                using (Stream output = File.Create(Path.Combine(stage, name))) { input.CopyTo(output); }
            }
            string powershell = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.System), @"WindowsPowerShell\v1.0\powershell.exe");
            var start = new ProcessStartInfo(powershell,
                "-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File \"" + Path.Combine(stage, "Install.ps1") + "\"") {
                WorkingDirectory = stage, UseShellExecute = false, CreateNoWindow = true
            };
            using (Process process = Process.Start(start)) { process.WaitForExit(); return process.ExitCode; }
        } catch (Exception ex) {
            MessageBox.Show(ex.Message, "Junae Worship Setup", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return 1;
        } finally {
            string temp = Path.GetFullPath(Path.GetTempPath()).TrimEnd(Path.DirectorySeparatorChar) + Path.DirectorySeparatorChar;
            if (Path.GetFullPath(stage).StartsWith(temp, StringComparison.OrdinalIgnoreCase) &&
                Path.GetFileName(stage).StartsWith("JunaeWorshipInstaller-", StringComparison.Ordinal)) {
                try { Directory.Delete(stage, true); } catch { }
            }
        }
    }
}
