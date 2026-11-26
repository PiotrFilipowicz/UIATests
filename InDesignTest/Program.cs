using Adapter.Adobe;
using System;
using UiaAdapter.ComRuntime;

namespace InDesign {
    internal static class Program {
        [System.STAThread]
        private static void Main(string[] args) {
            if (args.Length == 1 && args[0] == "--collections-only") {
                AdobeCollectionTests.Run();
                return;
            }
            if (args.Length == 1 && args[0] == "--interop-only") {
                DebuggerInvokingTests.RunInterop();
                return;
            }
            if (args.Length == 1 && args[0] == "--debugger-live") {
                DebuggerInvokingTests.RunLive();
                return;
            }
            if (args.Length == 1 && args[0] == "--debugger-only") {
                AdobeCollectionTests.Run();
                DebuggerInvokingTests.Run();
                return;
            }

            using var app = Application.Create("InDesign.Application");
            app.Documents.Add();

            CheckIndexing(app);


            Console.WriteLine($"Application: pointer=0x{app.ComPointer:X}, missing={app.IsMissing}");
            ProbeApplication(app, true);
            ProbeApplication(app, false);
            app.Quit();
            app.Dispose();
        }

        static void CheckIndexing(Application app) {
            // Keep the localized InDesign preset name for the name-based lookup.
            var byObject = app.MotionPresets["Ściemnienie"];
            var byIndex = app.MotionPresets[byObject.Index];
            var byId = app.MotionPresets.ItemByID(byIndex.Id);
            var previousItem = app.MotionPresets.PreviousItem(byObject);
            var nextItem = app.MotionPresets.NextItem(byObject);
            var firstItem = app.MotionPresets.FirstItem();
            var lastItem = app.MotionPresets.LastItem();
            var middleItem = app.MotionPresets.MiddleItem();
            var anyItem = app.MotionPresets.AnyItem();
            var byRange = app.MotionPresets.ItemByRange(1, 10);
            byRange = app.MotionPresets.ItemByRange(1, middleItem);
            byRange = app.MotionPresets.ItemByRange(firstItem, lastItem);
        }

        private static void ProbeApplication(Application app, bool isStatic) {
            var invokeMode = isStatic ? InvokeMode.Static : InvokeMode.Late;
            Console.WriteLine($"--- {invokeMode} ---");
            app.ComBehavior?.InvokeType = invokeMode;

            Probe("Name", () => app.Name);
            Probe("Version", () => app.Version);
            Probe("FullName", () => app.FullName);
            Probe("Visible", () => app.Visible);
            Probe("GetMemberNames", () => app.GetMemberNames().Length);
            Probe("Documents.Count", () => {
                using var documents = app.Documents;
                return $"{documents.Count}, missing={documents.IsMissing}, type={documents.GetType().Name}";
            });
            Probe("MenuActions.Count", () => {
                using var menuActions = app.MenuActions;
                return $"{menuActions.Count}, missing={menuActions.IsMissing}, type={menuActions.GetType().Name}";
            });
            Probe("MenuActions[1]", () => {
                using var menuActions = app.MenuActions;
                using var menuAction = menuActions[1];
                return $"missing={menuAction.IsMissing}, name={menuAction.Name}";
            });
            Probe("MenuActions.ItemByID", () => {
                using var menuActions = app.MenuActions;
                int id = menuActions.MiddleItem().Id;
                using var menuAction = menuActions.ItemByID(id);
                return $"missing={menuAction.IsMissing}, name={menuAction.Name}";
            });
            Probe("ItemByID missing", () => {
                using var menuActions = app.MenuActions;
                using var menuAction = menuActions.ItemByID(int.MaxValue);
                return $"missing={menuAction.IsMissing}";
            });
            Probe("ActiveDocument", () => {
                using var document = app.ActiveDocument;
                return $"missing={document.IsMissing}, type={document.GetType().Name}";
            });
            Probe("ExtractLabel", () => app.ExtractLabel("__UIA_DIAGNOSTIC__"));
        }

        private static void Probe<T>(string name, Func<T> operation) {
            var stopwatch = System.Diagnostics.Stopwatch.StartNew();
            try {
                T value = operation();
                Console.WriteLine($"PASS {name,-20} {stopwatch.ElapsedMilliseconds,5} ms  {value}");
            }
            catch (Exception exception) {
                Console.WriteLine($"FAIL {name,-20} {stopwatch.ElapsedMilliseconds,5} ms  {exception.GetType().Name}: {exception.Message}");
                Console.WriteLine($"     HRESULT=0x{exception.HResult:X8}");
            }
        }
    }
}
