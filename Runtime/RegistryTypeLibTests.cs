using Microsoft.Win32;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using CiaAdapter;

[assembly: SupportedOSPlatform("windows")]

static class RegistryTypeLibTests {
    public static void Run() {
        string path = $@"Software\CiaAdapter.Tests\{Guid.NewGuid():N}";
        try {
            using var root = Registry.CurrentUser.CreateSubKey(path);
            Guid registered = Guid.NewGuid();
            Guid interfaceOnly = Guid.NewGuid();
            using (var key = root.CreateSubKey($@"TypeLib\{registered:B}\1.0")) { }
            using (var key = root.CreateSubKey($@"TypeLib\{registered:B}\2.0")) { }
            using (var key = root.CreateSubKey(@"TypeLib\invalid")) { }
            AddInterface(root, registered, "1.0");
            AddInterface(root, interfaceOnly, "3.0");
            AddInterface(root, interfaceOnly, "3.0");
            using (var key = root.CreateSubKey($@"Interface\{Guid.NewGuid():B}\TypeLib"))
                key.SetValue("", "invalid-guid");
            using (var key = root.CreateSubKey($@"Interface\{Guid.NewGuid():B}\ProxyStubClsid32"))
                key.SetValue("", Guid.NewGuid().ToString("B"));

            var errors = new List<string>();
            var entries = RegistryTypeLibScanner.Collect(root, errors.Add);
            Check(entries.Count == 3 && errors.Count == 0, "deduplication and malformed registry entries");
            Check(entries.Count(entry => entry.Guid == registered && entry.Version == null) == 1, "TypeLib discovery without CLSID or ProgID");
            Check(entries.Single(entry => entry.Guid == interfaceOnly).Version == "3.0", "interface-only TypeLib reference/version");
            Check(entries.Single(entry => entry.Guid == interfaceOnly).Source.Contains(@"\Interface\"), "interface source diagnostics");
            CheckNameLookup(root);

            Guid stdole = new("00020430-0000-0000-C000-000000000046");
            string libraryPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.System), "stdole2.tlb");
            Check(File.Exists(libraryPath), "Windows stdole2.tlb required for native load test");
            using (var key = root.CreateSubKey($@"TypeLib\{stdole:B}\1.0\409\win32"))
                key.SetValue("", libraryPath);
            using (var key = root.CreateSubKey($@"TypeLib\{stdole:B}\2.0\409\win32"))
                key.SetValue("", libraryPath);
            var library = TlbResolver.TypeLib.GetFromRegistry(root, stdole, "missing-version");
            Check(library != null, "non-neutral locale and platform/version fallback");
            library!.GetLibAttr(out IntPtr attributes);
            try {
                var attr = Marshal.PtrToStructure<System.Runtime.InteropServices.ComTypes.TYPELIBATTR>(attributes);
                Check(attr.guid == stdole, "loaded registered library identity");
            }
            finally { library.ReleaseTLibAttr(attributes); }
            Check(TlbResolver.TypeLib.GetFromRegistry(root, Guid.NewGuid()) == null, "unregistered interface library");
            Console.WriteLine("PASS: TypeLib/Interface discovery without CLSID, deduplication, versions, locales and native library loading.");
        }
        finally {
            Registry.CurrentUser.DeleteSubKeyTree(path, throwOnMissingSubKey: false);
        }
    }

    private static void AddInterface(RegistryKey root, Guid library, string version) {
        using var key = root.CreateSubKey($@"Interface\{Guid.NewGuid():B}\TypeLib");
        key.SetValue("", library.ToString("B"));
        key.SetValue("Version", version);
    }

    private static void CheckNameLookup(RegistryKey parent) {
        using var root = parent.CreateSubKey("NameLookup");
        Guid library = Guid.NewGuid();
        Guid other = Guid.NewGuid();
        Guid classId = Guid.NewGuid();
        Guid interfaceId = Guid.NewGuid();
        using (var key = root.CreateSubKey($@"TypeLib\{library:B}"))
            key.SetValue("", "Library root name");
        foreach (string version in new[] { "1.0", "2.0" }) {
            using var key = root.CreateSubKey($@"TypeLib\{library:B}\{version}");
            key.SetValue("", "System_Windows_Forms");
        }
        using (var key = root.CreateSubKey($@"TypeLib\{other:B}\1.0"))
            key.SetValue("", "Ambiguous name");
        foreach (var (branch, id, label) in new[] {
            ("CLSID", classId, "Class name"), ("Interface", interfaceId, "Interface name")
        }) {
            using var entry = root.CreateSubKey($@"{branch}\{id:B}");
            entry.SetValue("", label);
            using var link = entry.CreateSubKey("TypeLib");
            link.SetValue("", library.ToString("B"));
            link.SetValue("Version", "2.0");
        }
        using (var key = root.CreateSubKey($@"Interface\{Guid.NewGuid():B}"))
            key.SetValue("", "Unlinked interface");
        var errors = new List<string>();
        IReadOnlyList<RegisteredTypeLib> Find(string name) => RegistryTypeLibScanner.Collect(root, errors.Add, name);
        var versions = Find("system_windows_forms");
        Check(versions.Count == 2 && versions.All(entry => entry.Guid == library), "case-insensitive TypeLib version names without ProgID");
        Check(versions.Select(entry => entry.Version).Order().SequenceEqual(new[] { "1.0", "2.0" }), "matching versions retained");
        Check(Find("Library root name").Single().Guid == library, "TypeLib root description");
        Check(Find("CLASS NAME").Single().Guid == library, "CLSID friendly name");
        Check(Find("Interface name").Single().Version == "2.0", "Interface friendly name and linked version");
        Check(Find(classId.ToString("B")).Single().Guid == library, "CLSID key lookup");
        Check(Find(interfaceId.ToString("B")).Single().Guid == library, "Interface key lookup");
        Check(Find(library.ToString("B")).Single().Guid == library, "TypeLib GUID lookup");
        Check(Find("Windows_Forms").Count == 0, "no arbitrary substring matches");
        Check(Find("Unlinked interface").Count == 0 && Find("Missing name").Count == 0, "unlinked and absent names");
        using (var key = root.CreateSubKey($@"CLSID\{Guid.NewGuid():B}")) {
            key.SetValue("", "Ambiguous name");
            using var link = key.CreateSubKey("TypeLib");
            link.SetValue("", library.ToString("B"));
        }
        Check(Find("Ambiguous name").Select(entry => entry.Guid).ToHashSet().SetEquals(new[] { library, other }), "ambiguous names retain distinct libraries");
        Check(errors.Count == 0, "name lookup registry diagnostics");
        Console.WriteLine("PASS: registry name lookup across TypeLib, CLSID and Interface, case, versions, GUIDs and ambiguity candidates.");
    }

    private static void Check(bool condition, string message) {
        if (!condition)
            throw new InvalidOperationException(message);
    }
}
