using System;
using System.Collections.Generic;
using System.IO;

namespace PPTimeline
{
    internal static class InstallTransaction
    {
        internal const string Product = "PPTimeline";
        internal const string LegacyProduct = "Cueweave";
        private static readonly string[] Extensions = { ".exe", ".exe.config", ".ppam" };

        internal static string InstalledFile(string appData, string product, string extension)
        {
            return Path.Combine(appData, product, product + extension);
        }

        private static bool SameFile(string a, string b)
        {
            return string.Equals(Path.GetFullPath(a), Path.GetFullPath(b), StringComparison.OrdinalIgnoreCase);
        }

        // Snapshot both registrations before changing either. PowerPoint can drop
        // an AddIn object from its collection as soon as Registered is cleared.
        private sealed class Registration
        {
            internal readonly string PathName;
            internal readonly bool Exists;
            private readonly int registered, autoLoad, loaded;

            internal Registration(object collection, string path)
            {
                PathName = path;
                dynamic entry = Find(collection, path);
                Exists = entry != null;
                if (Exists)
                {
                    registered = Convert.ToInt32(entry.Registered);
                    autoLoad = Convert.ToInt32(entry.AutoLoad);
                    loaded = Convert.ToInt32(entry.Loaded);
                }
            }

            internal void Restore(object collection)
            {
                if (!Exists) return;
                dynamic entry = Find(collection, PathName) ?? ((dynamic)collection).Add(PathName);
                entry.Registered = registered;
                entry.AutoLoad = autoLoad;
                entry.Loaded = loaded;
            }
        }

        private static dynamic Find(object collection, string path)
        {
            dynamic addins = collection;
            for (int i = 1; i <= (int)addins.Count; i++)
            {
                dynamic entry = addins.Item(i);
                string full = (string)entry.FullName;
                if (!string.Equals(Path.GetFileName(full), Path.GetFileName(path), StringComparison.OrdinalIgnoreCase))
                    continue;
                if (!SameFile(full, path))
                    throw new InvalidOperationException("PowerPoint already has " + Path.GetFileName(path) +
                        " registered at " + full + ". Remove that registration in PowerPoint Add-ins before running setup.");
                return entry;
            }
            return null;
        }

        private static void Detach(object collection, string path)
        {
            dynamic entry = Find(collection, path);
            if (entry == null) return;
            entry.AutoLoad = 0;
            entry.Loaded = 0;
            entry.Registered = 0;
        }

        internal static void Apply(string source, string appData, object collection, bool uninstall)
        {
            string target = Path.Combine(appData, Product);
            if (SameFile(Path.Combine(source, Product + ".exe"), InstalledFile(appData, Product, ".exe")))
                throw new InvalidOperationException("Run setup from the extracted download folder.");
            var current = new Registration(collection, InstalledFile(appData, Product, ".ppam"));
            var legacy = new Registration(collection, InstalledFile(appData, LegacyProduct, ".ppam"));
            if (uninstall && !current.Exists && !legacy.Exists && !Directory.Exists(target) &&
                !Directory.Exists(Path.Combine(appData, LegacyProduct))) return;
            var previous = new List<string>();
            var installed = new List<string>();
            var work = Path.Combine(target, ".setup-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(work);
            bool restore = true;
            bool changesStarted = false;
            try
            {
                if (!uninstall)
                    foreach (string ext in Extensions)
                    {
                        string name = Product + ext;
                        if (!File.Exists(Path.Combine(source, name)))
                            throw new FileNotFoundException("Extract the complete Windows ZIP before installing. Missing " + name + ".");
                        File.Copy(Path.Combine(source, name), Path.Combine(work, name));
                    }
                changesStarted = true;
                if (current.Exists) Detach(collection, current.PathName);
                if (legacy.Exists) Detach(collection, legacy.PathName);
                foreach (string product in new[] { Product, LegacyProduct })
                    foreach (string ext in Extensions)
                    {
                        string path = InstalledFile(appData, product, ext);
                        if (!File.Exists(path)) continue;
                        File.Move(path, Path.Combine(work, Path.GetFileName(path) + ".previous"));
                        previous.Add(path);
                    }
                if (!uninstall)
                {
                    foreach (string ext in Extensions)
                    {
                        string destination = InstalledFile(appData, Product, ext);
                        File.Move(Path.Combine(work, Product + ext), destination);
                        installed.Add(destination);
                    }
                    dynamic entry = Find(collection, current.PathName) ?? ((dynamic)collection).Add(current.PathName);
                    entry.Registered = -1;
                    entry.Loaded = -1;
                    if (Convert.ToInt32(entry.Loaded) == 0)
                        throw new InvalidOperationException("PowerPoint did not enable PPTimeline. Check the message in PowerPoint and your Office add-in policy.");
                    entry.AutoLoad = -1;
                }
            }
            catch (Exception problem)
            {
                if (!changesStarted) throw;
                try
                {
                    Detach(collection, current.PathName);
                    foreach (string path in installed) File.Delete(path);
                    foreach (string path in previous)
                        File.Move(Path.Combine(work, Path.GetFileName(path) + ".previous"), path);
                    current.Restore(collection);
                    legacy.Restore(collection);
                }
                catch (Exception rollback)
                {
                    restore = false;
                    throw new InvalidOperationException("Setup stopped. Previous files are in " + work + ". " +
                        problem.Message + " Recovery: " + rollback.Message);
                }
                throw;
            }
            finally { if (restore) Directory.Delete(work, true); }
        }
    }
}
