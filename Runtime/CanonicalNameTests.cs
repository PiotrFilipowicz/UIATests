using CiaAdapter;

static class CanonicalNameTests {
    public static void Run() {
        var interfaces = Names("Application", "Range");
        var enums = Names("Color");
        var externalInterfaces = Names("Range", "Excel.Range", "Other.RANGE");
        var externalEnums = Names("Mode", "Shared.Mode");
        void Check(string input, string expected) {
            string actual = CanonicalTypeNames.Resolve(input, "Word", interfaces, enums,
                externalInterfaces, externalEnums);
            if (actual != expected) throw new Exception($"Canonical name: {input}: expected {expected}, got {actual}");
        }
        Check("application", "Application");
        Check("color", "Color");
        Check("Word.range", "Word.Range");
        Check("global::Excel.range?", "global::Excel.Range?");
        Check("Other.range", "Other.RANGE");
        Check("Shared.mode", "Shared.Mode");
        Check("Unknown.range", "Unknown.range");
        Check("missing", "missing");
        Check("", "");
        Console.WriteLine("PASS: canonical local/external names, collisions, global qualification and nullable suffix.");
    }

    private static HashSet<string> Names(params string[] names) => new(names, StringComparer.OrdinalIgnoreCase);
}
