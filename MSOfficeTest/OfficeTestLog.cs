using System;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Text;

/// <summary>Immediately flushed journal: a START without END/ERROR identifies a blocked call.</summary>
internal static class OfficeTestLog {
    private static readonly object Sync = new();
    private static readonly Stopwatch RunClock = Stopwatch.StartNew();
    private static StreamWriter? _writer;
    private static string _scenario = "startup";
    private static long _operationId;

    public static string Initialize() {
        int processId;
        using (Process process = Process.GetCurrentProcess()) {
            processId = process.Id;
        }
        string folder = Path.Combine(Path.GetTempPath(), "UiaOfficeTests");
        Directory.CreateDirectory(folder);
        string path = Path.Combine(folder, $"office-{DateTime.UtcNow:yyyyMMdd-HHmmss}-{processId}-{Guid.NewGuid():N}.tsv");
        _writer = new StreamWriter(new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.Read), new UTF8Encoding(false)) { AutoFlush = true };
        _writer.WriteLine("utc\trun_ms\tthread\tscenario\toperation_id\tstate\toperation\tduration_ms\tdetail");
        Write(0, "RUN", "Initialize", null, $"pid={processId}; framework={System.Runtime.InteropServices.RuntimeInformation.FrameworkDescription}; architecture={System.Runtime.InteropServices.RuntimeInformation.ProcessArchitecture}");
        return path;
    }

    public static void SetScenario(string scenario) => _scenario = scenario;

    public static T Measure<T>(string operation, Func<T> action) {
        long id = System.Threading.Interlocked.Increment(ref _operationId);
        Write(id, "START", operation, null, "");
        var clock = Stopwatch.StartNew();
        try {
            T result = action();
            Write(id, "END", operation, clock.Elapsed.TotalMilliseconds, "");
            return result;
        } catch (Exception exception) {
            Write(id, "ERROR", operation, clock.Elapsed.TotalMilliseconds,
                $"HRESULT=0x{exception.HResult:X8}; {exception}");
            throw;
        }
    }

    public static void Measure(string operation, Action action) =>
        Measure(operation, () => { action(); return true; });

    public static void Close() {
        lock (Sync) {
            Write(0, "RUN", "Finished", RunClock.Elapsed.TotalMilliseconds, "");
            _writer?.Dispose();
            _writer = null;
        }
    }

    private static string Field(string value) => value.Replace("\t", "\\t").Replace("\r", "\\r").Replace("\n", "\\n");

    private static void Write(long id, string state, string operation, double? duration, string detail) {
        lock (Sync) {
            _writer?.WriteLine(string.Join("\t",
                DateTime.UtcNow.ToString("O", CultureInfo.InvariantCulture),
                RunClock.Elapsed.TotalMilliseconds.ToString("F3", CultureInfo.InvariantCulture),
                Environment.CurrentManagedThreadId.ToString(CultureInfo.InvariantCulture),
                Field(_scenario), id.ToString(CultureInfo.InvariantCulture), state, Field(operation),
                duration?.ToString("F3", CultureInfo.InvariantCulture) ?? "", Field(detail)));
        }
    }
}
