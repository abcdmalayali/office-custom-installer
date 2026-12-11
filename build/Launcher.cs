// Office Custom Installer.exe - runs the PowerShell window INSIDE this process (Windows' built-in
// PowerShell 5.1 engine, System.Management.Automation), so Windows shows it as its own app.
// office-installer.ps1, office-remove.ps1 and app.ico are packed inside the .exe (Microsoft's Office
// Deployment Tool is NOT: the program downloads it from Microsoft on first use). On start they are copied to a new private folder in the admin's %TEMP% and
// deleted again when the window closes (the window does not close while Office setup runs).
// Build: build\build.ps1 (C# compiler that ships with Windows / .NET Framework 4.x).
using System;
using System.IO;
using System.Management.Automation;
using System.Management.Automation.Runspaces;
using System.Reflection;
using System.Text;
using System.Threading;
using System.Windows.Forms;

[assembly: AssemblyTitle("Office Custom Installer")]
[assembly: AssemblyDescription("Install Office with only the apps you choose, or uninstall and clean it up completely")]
[assembly: AssemblyCompany("")]
[assembly: AssemblyProduct("Office Custom Installer")]
[assembly: AssemblyCopyright("MIT License - Office Custom Installer contributors")]
[assembly: AssemblyVersion("2.1.0.0")]
[assembly: AssemblyFileVersion("2.1.0.0")]

static class Launcher
{
    static readonly string[] Files = { "office-installer.ps1", "office-remove.ps1", "app.ico" };

    [STAThread]
    static int Main(string[] args)
    {
        string dir = Path.Combine(Path.GetTempPath(), "OfficeCustomInstaller-" + Guid.NewGuid().ToString("N"));
        try
        {
            Directory.CreateDirectory(dir);
            Assembly asm = Assembly.GetExecutingAssembly();
            foreach (string name in Files)
            {
                using (Stream s = asm.GetManifestResourceStream(name))
                using (FileStream f = File.Create(Path.Combine(dir, name)))
                {
                    s.CopyTo(f);
                }
            }

            InitialSessionState iss = InitialSessionState.CreateDefault();
            iss.ExecutionPolicy = Microsoft.PowerShell.ExecutionPolicy.Bypass;
            using (Runspace rs = RunspaceFactory.CreateRunspace(iss))
            {
                rs.ApartmentState = ApartmentState.STA;          // WPF window needs STA
                rs.ThreadOptions = PSThreadOptions.UseCurrentThread;
                rs.Open();
                using (PowerShell ps = PowerShell.Create())
                {
                    ps.Runspace = rs;
                    ps.AddCommand(Path.Combine(dir, "office-installer.ps1"));
                    // extra arguments go to the window script, e.g. -NoInstall
                    for (int i = 0; i < args.Length; i++)
                    {
                        if (!args[i].StartsWith("-")) continue;
                        string name = args[i].Substring(1);
                        if (i + 1 < args.Length && !args[i + 1].StartsWith("-")) { ps.AddParameter(name, args[i + 1]); i++; }
                        else ps.AddParameter(name, true);
                    }
                    ps.Invoke();
                    if (ps.HadErrors && ps.Streams.Error.Count > 0)
                    {
                        StringBuilder sb = new StringBuilder();
                        foreach (ErrorRecord e in ps.Streams.Error) sb.AppendLine(e.ToString());
                        MessageBox.Show(sb.ToString(), "Office Custom Installer - error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return 1;
                    }
                }
            }
            return 0;
        }
        catch (Exception e)
        {
            MessageBox.Show(e.Message, "Office Custom Installer", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return 1;
        }
        finally
        {
            try { Directory.Delete(dir, true); } catch { }
        }
    }
}
