static class DiagnosticLogTests {
    public static void Run() {
        string path = OfficeTestLog.Initialize();
        try {
            OfficeTestLog.SetScenario("diagnostic-test");
            OfficeTestLog.Measure("successful-call", () => { });
            var expected = new InvalidOperationException("test failure");
            try {
                OfficeTestLog.Measure("failed-call", () => { throw expected; });
                throw new Exception("Logger swallowed an exception.");
            } catch (InvalidOperationException actual) when (ReferenceEquals(actual, expected)) { }
            // Read while the writer is open: entries must already be visible if COM blocks next.
            using var stream = new System.IO.FileStream(path, System.IO.FileMode.Open,
                System.IO.FileAccess.Read, System.IO.FileShare.ReadWrite);
            using var reader = new System.IO.StreamReader(stream);
            string content = reader.ReadToEnd();
            if (!content.Contains("\tSTART\tsuccessful-call\t") ||
                !content.Contains("\tEND\tsuccessful-call\t") ||
                !content.Contains("\tSTART\tfailed-call\t") ||
                !content.Contains("\tERROR\tfailed-call\t") ||
                !content.Contains("test failure")) {
                throw new Exception("Incomplete or unflushed diagnostic log.");
            }
        } finally { OfficeTestLog.Close(); }
        Console.WriteLine($"PASS: diagnostic log start/end/error, immediate flush and exception propagation ({path}).");
    }
}
