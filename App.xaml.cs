using System;
using System.Linq;
using System.Threading;
using System.Windows;

namespace NextMeetingOverlay;

public partial class App : Application
{
    private static Mutex? _singleInstance;

    protected override void OnStartup(StartupEventArgs e)
    {
        int profileArg = Array.IndexOf(e.Args, "--profile");
        if (profileArg >= 0 && profileArg + 1 < e.Args.Length)
            Settings.Profile = string.Concat(e.Args[profileArg + 1].Where(char.IsLetterOrDigit));

        int demoArg = Array.IndexOf(e.Args, "--demo-screenshot");
        if (demoArg >= 0 && demoArg + 1 < e.Args.Length)
        {
            Demo.ExportPath = System.IO.Path.GetFullPath(e.Args[demoArg + 1]);
            Settings.Profile = "demo";   // never touches the real settings
        }

        // Restart after a restore/import: the old instance is still shutting down - wait for it, then take its place.
        int waitArg = Array.IndexOf(e.Args, "--wait-pid");
        if (waitArg >= 0 && waitArg + 1 < e.Args.Length && int.TryParse(e.Args[waitArg + 1], out var oldPid))
        {
            try { System.Diagnostics.Process.GetProcessById(oldPid).WaitForExit(15000); } catch { /* already gone */ }
        }

        _singleInstance = new Mutex(true, @"Local\NextMeetingOverlay_SingleInstance" + Settings.Profile, out var isFirst);
        if (!isFirst)
        {
            Shutdown();
            return;
        }

        if (Settings.Profile == null) Autostart.Repair();

        base.OnStartup(e);
        new MainWindow().Show();
    }
}
