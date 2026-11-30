using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace Cueweave
{
    internal static class Setup
    {
        private static readonly string[] Payload = { "Cueweave.exe", "Cueweave.exe.config", "Cueweave.ppam" };

        internal static void Run(bool uninstall)
        {
            string here = Path.GetFullPath(AppDomain.CurrentDomain.BaseDirectory);
            string target = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Cueweave");
            string addin = Path.Combine(target, "Cueweave.ppam");
            if (SameFile(Path.Combine(here, Payload[0]), Path.Combine(target, Payload[0])))
                throw new InvalidOperationException("Run setup from the extracted download folder.");
            if (!uninstall)
                foreach (string name in Payload)
                    if (!File.Exists(Path.Combine(here, name)))
                        throw new FileNotFoundException("Extract the complete Windows ZIP before installing. Missing " + name + ".");

            dynamic ppt;
            try { ppt = Marshal.GetActiveObject("PowerPoint.Application"); }
            catch (COMException) { throw new InvalidOperationException("Open desktop PowerPoint with a presentation, then run setup again."); }
            dynamic collection = ppt.AddIns;
            dynamic previous = Find(collection, addin);
            // Validate ownership before touching files or another registered add-in.
            if (previous != null && !SameFile((string)previous.FullName, addin))
                throw new InvalidOperationException("PowerPoint has another Cueweave.ppam registered at " +
                    (string)previous.FullName + ". Remove it in PowerPoint Add-ins before installing this copy.");
            if (uninstall && previous == null && !Directory.Exists(target))
            {
                MessageBox.Show("Cueweave is already uninstalled.", "Cueweave");
                return;
            }
            Directory.CreateDirectory(target);
            string work = Path.Combine(target, ".setup-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(work);
            bool wasInstalled = previous != null;
            bool wasLoaded = wasInstalled && Convert.ToInt32(previous.Loaded) != 0;
            bool wasAuto = wasInstalled && Convert.ToInt32(previous.AutoLoad) != 0;
            bool wasRegistered = wasInstalled && Convert.ToInt32(previous.Registered) != 0;
            var backedUp = new List<string>();
            var installed = new List<string>();
            bool restore = true;
            bool changesStarted = false;
            try
            {
                if (!uninstall)
                    foreach (string name in Payload)
                        File.Copy(Path.Combine(here, name), Path.Combine(work, name));
                // Staging precedes the first change to the PowerPoint registration.
                changesStarted = true;
                if (wasInstalled) Detach(collection, addin);
                foreach (string name in Payload)
                {
                    string dst = Path.Combine(target, name);
                    if (File.Exists(dst))
                    {
                        File.Move(dst, Path.Combine(work, name + ".previous"));
                        backedUp.Add(name);
                    }
                    if (!uninstall)
                    {
                        File.Move(Path.Combine(work, name), dst);
                        installed.Add(name);
                    }
                }
                if (!uninstall)
                {
                    dynamic entry = collection.Add(addin);
                    entry.Registered = -1;
                    entry.Loaded = -1;
                    if (Convert.ToInt32(entry.Loaded) == 0)
                        throw new InvalidOperationException("PowerPoint did not enable Cueweave. Check the message in PowerPoint and your Office add-in policy.");
                    entry.AutoLoad = -1;
                }
            }
            catch (Exception problem)
            {
                if (!changesStarted) throw;
                try
                {
                    Detach(collection, addin);
                    foreach (string name in installed) File.Delete(Path.Combine(target, name));
                    foreach (string name in backedUp) File.Move(Path.Combine(work, name + ".previous"), Path.Combine(target, name));
                    if (wasInstalled)
                    {
                        dynamic old = Find(collection, addin) ?? collection.Add(addin);
                        old.Registered = wasRegistered ? -1 : 0;
                        old.AutoLoad = wasAuto ? -1 : 0;
                        old.Loaded = wasLoaded ? -1 : 0;
                    }
                }
                catch (Exception rollback)
                {
                    restore = false;
                    throw new InvalidOperationException("Setup stopped. Previous files are in " + work + ". " +
                        problem.Message + " Recovery: " + rollback.Message);
                }
                throw;
            }
            finally
            {
                if (restore) Directory.Delete(work, true);
            }
            MessageBox.Show(uninstall ? "Cueweave has been removed from PowerPoint." :
                "Cueweave is ready. In PowerPoint, select Timeline → Open timeline.", "Cueweave",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private static bool SameFile(string first, string second)
        {
            return string.Equals(Path.GetFullPath(first), Path.GetFullPath(second), StringComparison.OrdinalIgnoreCase);
        }

        private static dynamic Find(dynamic addins, string path)
        {
            for (int i = 1; i <= (int)addins.Count; i++)
            {
                dynamic entry = addins.Item(i);
                if (string.Equals(Path.GetFileName((string)entry.FullName), Path.GetFileName(path),
                                  StringComparison.OrdinalIgnoreCase)) return entry;
            }
            return null;
        }

        private static void Detach(dynamic addins, string path)
        {
            dynamic entry = Find(addins, path);
            if (entry == null || !SameFile((string)entry.FullName, path)) return;
            entry.AutoLoad = 0;
            entry.Loaded = 0;
            entry.Registered = 0;
        }
    }
}
