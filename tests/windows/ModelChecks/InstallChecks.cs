using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using PPTimeline;

internal static class InstallChecks
{
    // Use the 1-based collection and MsoTriState properties consumed by setup.
    internal sealed class Addins
    {
        private readonly List<Entry> all = new List<Entry>();
        internal string RefuseLoad;
        internal int Count { get { return all.Count; } }
        internal Entry Item(int index) { return all[index - 1]; }
        internal Entry Add(string fullName)
        {
            if (!File.Exists(fullName)) throw new FileNotFoundException(fullName);
            if (all.Any(a => a.FullName == fullName)) throw new Exception("Duplicate Office registration: " + fullName);
            var item = new Entry(this, fullName);
            all.Add(item);
            return item;
        }
        internal void Remove(Entry item) { all.Remove(item); }
    }

    internal sealed class Entry
    {
        private readonly Addins parent;
        internal string FullName { get; private set; }
        private int registered, loaded, autoLoad;
        internal Entry(Addins parent, string path) { this.parent = parent; FullName = path; }
        internal int Registered
        {
            get { return registered; }
            set { registered = value; if (value == 0) parent.Remove(this); }
        }
        internal int AutoLoad
        {
            get { return autoLoad; }
            set { autoLoad = value; if (value != 0) registered = -1; }
        }
        internal int Loaded
        {
            get { return loaded; }
            set { loaded = value != 0 && parent.RefuseLoad == FullName ? 0 : value; }
        }
    }

    private static readonly string[] Extensions = { ".exe", ".exe.config", ".ppam" };
    private static void WritePayload(string directory, string name, string data)
    {
        Directory.CreateDirectory(directory);
        foreach (var ext in Extensions) File.WriteAllText(Path.Combine(directory, name + ext), data + ext);
    }

    private static void Require(bool ok, string name)
    {
        if (!ok) throw new Exception("Installer check failed: " + name);
    }

    private static void PayloadEquals(string directory, string name, string data)
    {
        foreach (var ext in Extensions)
        {
            string path = Path.Combine(directory, name + ext);
            Require(data == null ? !File.Exists(path) : File.ReadAllText(path) == data + ext, name + ext);
        }
    }

    private static Entry Enable(Addins collection, string path, int auto)
    {
        var entry = collection.Add(path);
        entry.Registered = -1;
        entry.Loaded = -1;
        entry.AutoLoad = auto;
        return entry;
    }

    private static void ExpectFailure<T>(Action action) where T : Exception
    {
        try { action(); }
        catch (T) { return; }
        throw new Exception("Expected installer failure " + typeof(T).Name);
    }

    internal static void Run(string root)
    {
        const string oldName = "Cueweave", name = "PPTimeline";
        string source = Path.Combine(root, "download"), profile = Path.Combine(root, "profile");
        string legacy = Path.Combine(profile, oldName), current = Path.Combine(profile, name);
        string oldAddin = Path.Combine(legacy, oldName + ".ppam"), newAddin = Path.Combine(current, name + ".ppam");
        string unrelated = Path.Combine(legacy, "User study.pptx");
        var registrations = new Addins();
        WritePayload(source, name, "preview");
        WritePayload(legacy, oldName, "previous");
        File.WriteAllText(unrelated, "independently saved presentation");
        var original = Enable(registrations, oldAddin, 0);

        // Missing download files must leave the existing install completely alone.
        File.Delete(Path.Combine(source, name + ".exe.config"));
        ExpectFailure<FileNotFoundException>(() => InstallTransaction.Apply(source, profile, registrations, false));
        Require(registrations.Count == 1 && registrations.Item(1) == original && original.Loaded == -1, "staging failure");
        PayloadEquals(legacy, oldName, "previous");

        // Office rejecting the new add-in must restore all files and the old flags.
        WritePayload(source, name, "preview");
        registrations.RefuseLoad = newAddin;
        ExpectFailure<InvalidOperationException>(() => InstallTransaction.Apply(source, profile, registrations, false));
        Require(registrations.Count == 1 && registrations.Item(1).FullName == oldAddin &&
                registrations.Item(1).Registered == -1 && registrations.Item(1).Loaded == -1 &&
                registrations.Item(1).AutoLoad == 0, "registration rollback");
        PayloadEquals(legacy, oldName, "previous");
        PayloadEquals(current, name, null);

        registrations.RefuseLoad = null;
        InstallTransaction.Apply(source, profile, registrations, false);
        Require(registrations.Count == 1 && registrations.Item(1).FullName == newAddin &&
                registrations.Item(1).Loaded == -1 && registrations.Item(1).AutoLoad == -1, "upgrade registration");
        PayloadEquals(legacy, oldName, null);
        PayloadEquals(current, name, "preview");
        // Retried update and a system containing both managed registrations.
        WritePayload(legacy, oldName, "old reinstalled");
        Enable(registrations, oldAddin, -1);
        WritePayload(source, name, "second build");
        InstallTransaction.Apply(source, profile, registrations, false);
        Require(registrations.Count == 1 && registrations.Item(1).FullName == newAddin, "deduplicated upgrade");
        PayloadEquals(current, name, "second build");

        InstallTransaction.Apply(source, profile, registrations, true);
        InstallTransaction.Apply(source, profile, registrations, true);
        Require(registrations.Count == 0 && File.ReadAllText(unrelated) == "independently saved presentation",
                "uninstall touched an unrelated file or registration");
        PayloadEquals(legacy, oldName, null);
        PayloadEquals(current, name, null);
        // Standalone new installs and custom registrations of a same-named add-in.
        InstallTransaction.Apply(source, profile, registrations, false);
        Require(registrations.Count == 1 && registrations.Item(1).Loaded == -1, "clean install");
        InstallTransaction.Apply(source, profile, registrations, true);
        string foreignPath = Path.Combine(root, name + ".ppam");
        File.WriteAllText(foreignPath, "custom");
        var foreign = Enable(registrations, foreignPath, -1);
        ExpectFailure<InvalidOperationException>(() => InstallTransaction.Apply(source, profile, registrations, false));
        Require(registrations.Count == 1 && registrations.Item(1) == foreign && foreign.Loaded == -1 &&
                File.ReadAllText(foreignPath) == "custom", "foreign registration");
        Console.WriteLine("PASS fresh install, Cueweave migration, rollback on refused load, duplicate registration, retry, uninstall and custom add-in isolation.");
    }
}
