using System;
using System.Diagnostics;
using System.IO;
using System.Threading;
using System.Windows.Forms;

namespace PPTimeline
{
    internal static class Program
    {
        [STAThread]
        private static int Main(string[] args)
        {
            try
            {
                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
                if (args.Length > 1 || (args.Length == 1 && args[0] != "--install" && args[0] != "--uninstall"))
                    throw new ArgumentException("Start PPTimeline from its PowerPoint tab, or run one of the setup commands.");

                // Coordinate setup and active windows with the previous Cueweave release.
                using (var gate = new Mutex(false, @"Local\Cueweave.Setup"))
                {
                    if (!Acquire(gate))
                        throw new InvalidOperationException("PPTimeline setup or startup is already in progress.");
                    bool gateOwned = true;
                    try
                    {
                        if (args.Length == 1)
                        {
                            if (InstalledCompanionIsRunning())
                                throw new InvalidOperationException("Close each timeline using its × button, then run setup again.");
                            Setup.Run(args[0] == "--uninstall");
                        }
                        else
                            using (var host = new TimelineHost())
                            using (var session = new Mutex(false, @"Local\Cueweave.Timeline." + host.PowerPointProcessId))
                            {
                                if (!Acquire(session)) return 0;
                                try
                                {
                                    gate.ReleaseMutex();
                                    gateOwned = false;
                                    using (var timeline = new TimelineWindow(host)) Application.Run();
                                }
                                finally { session.ReleaseMutex(); }
                            }
                    }
                    finally { if (gateOwned) gate.ReleaseMutex(); }
                }
                return 0;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "PPTimeline", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return 1;
            }
        }

        private static bool Acquire(Mutex mutex)
        {
            try { return mutex.WaitOne(0); }
            catch (AbandonedMutexException) { return true; }
        }

        private static bool InstalledCompanionIsRunning()
        {
            string appData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            using (var self = Process.GetCurrentProcess())
                foreach (string product in new[] { InstallTransaction.Product, InstallTransaction.LegacyProduct })
                    foreach (var process in Process.GetProcessesByName(product))
                        using (process)
                        {
                            if (process.Id == self.Id || process.SessionId != self.SessionId) continue;
                            try
                            {
                                if (string.Equals(process.MainModule.FileName, InstallTransaction.InstalledFile(appData, product, ".exe"), StringComparison.OrdinalIgnoreCase))
                                    return true;
                            }
                            catch (InvalidOperationException) { /* process exited */ }
                        }
            return false;
        }
    }
}
