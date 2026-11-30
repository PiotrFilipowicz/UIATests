using System;
using System.Security.Permissions;

public class Tests {
    private static readonly Dictionary<string, bool> TestResults = new Dictionary<string, bool>();

    public static void ExecuteTest(string appName, Action testAction, string reportKey) {
        TestLog.SetScenario(reportKey);
        Console.ForegroundColor = ConsoleColor.Cyan;
        Console.Write($"[TEST] Running {appName}... ");
        Console.ResetColor();

        try {
            TestLog.Measure("Scenario", testAction);
            Console.ForegroundColor = ConsoleColor.Green;
            Console.WriteLine("PASSED");
            TestResults[reportKey] = true;
        }
        catch (Exception ex) {
            Console.ForegroundColor = ConsoleColor.Red;
            Console.WriteLine("FAILED");
            Console.WriteLine($" Error: {ex.Message}");
            if (ex.InnerException != null) {
                Console.WriteLine($" Inner exception: {ex.InnerException.Message}");
            }
            TestResults[reportKey] = false;
        }
        finally {
            Console.ResetColor();
        }
    }

    public static void Runner(Action action) {
        Console.ResetColor();
        Console.WriteLine($"Diagnostic log: {TestLog.Initialize()}");
        try {

            Console.WriteLine("=========================================================");
            Console.WriteLine(" STARTING EXTENDED INTEGRATION TESTS (.NET 10) ");
            Console.WriteLine("=========================================================\n");

            Console.WriteLine("\n--- ENGINES START: Mixed (Early Invoking + Late Invoking Fallback) ---");
            action();

            PrintSummaryReport();
        }
        finally { TestLog.Close(); }
    }

    public static void PrintSummaryReport() {
        Console.WriteLine("\n=========================================================");
        Console.WriteLine(" TEST SUMMARY ");
        Console.WriteLine("=========================================================");

        bool allPassed = true;
        foreach (var result in TestResults) {
            Console.Write($" {result.Key,-35} : ");
            if (result.Value) {
                Console.ForegroundColor = ConsoleColor.Green;
                Console.WriteLine("PASSED");
            }
            else {
                Console.ForegroundColor = ConsoleColor.Red;
                Console.WriteLine("FAILED");
                allPassed = false;
            }
            Console.ResetColor();
        }

        Console.WriteLine("=========================================================");
        if (allPassed) {
            Console.ForegroundColor = ConsoleColor.Green;
            Console.WriteLine(" ALL TESTS PASSED :) ");
        }
        else {
            Console.ForegroundColor = ConsoleColor.Red;
            Console.WriteLine(" ONE OR MORE TEST SCENARIOS FAILED ");
            Environment.ExitCode = 1;
        }
        Console.ResetColor();
        Console.WriteLine("=========================================================");
    }
}
