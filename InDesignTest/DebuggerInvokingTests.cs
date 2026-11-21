using System;
using System.Linq;
using System.Reflection;
using AdobeAdapter;
using UiaAdapter.ComRuntime;

namespace InDesign;

internal static class DebuggerInvokingTests {
    private static readonly Type NodeType = typeof(ComProxy).Assembly.GetType("AdobeAdapter.ComGeneratedPropertyNode", throwOnError: true)!;

    public static void Run() {
        using var dispatch = new DebuggerDispatchStub();
        using (var app = new Application(dispatch.Pointer)) {
            var comBehavior = app.ComBehavior!;
            comBehavior.Tracker.GetCheckPoint();
            try {
                Check(comBehavior.InvokeType == InvokeMode.Static && !app.IsLate, "default invoking mode");
                CheckNode(app, "ActiveScriptUndoMode", idUndoModes.idScriptRequest, "");
                Check(dispatch.LookupCount == 0, "static getter must not resolve the name");

                using var preset = new MotionPreset(app);
                CheckNode(preset, "Index", -42, "");
                object collectionNode = CreateNode(app, "AllCellStyles");
                Check(ReadValue(collectionNode) is Objects, "debugger must retain the declared Objects type without COM type info");
                var collection = (Objects)ReadValue(collectionNode)!;
                Check(ReferenceEquals(collection.ComBehavior, comBehavior) && !collection.IsLate, "invoking mode inheritance");
                CheckCollectionItem(collection, dispatch, 0, "");

                comBehavior.InvokeType = InvokeMode.Late;
                int lookups = dispatch.LookupCount;
                CheckNode(app, "ActiveScriptUndoMode", idUndoModes.idScriptRequest, " [late]");
                Check(dispatch.LookupCount > lookups, "late getter must resolve the name");
                CheckCollectionItem(collection, dispatch, DebuggerDispatchStub.DynamicItemId, " [late]");

                comBehavior.InvokeType = InvokeMode.Static;
                dispatch.RejectStatic = true;
                CheckNode(app, "ActiveScriptUndoMode", idUndoModes.idScriptRequest, " [fallback]");
                dispatch.RejectStatic = false;

                app.IsLate = true;
                CheckNode(app, "ActiveScriptUndoMode", idUndoModes.idScriptRequest, " [late]");
                app.IsLate = false;

                Type dynamicNodeType = typeof(ComProxy).Assembly.GetType("AdobeAdapter.ComPropertyNode", throwOnError: true)!;
                object dynamicNode = Activator.CreateInstance(dynamicNodeType, [app, "AllCellStyles"])!;
                var dynamicCollection = (ComProxy)dynamicNodeType.GetProperty("Value")!.GetValue(dynamicNode)!;
                Check(dynamicCollection.IsLate, "dynamic display must explicitly propagate late invoking");
                Check(!app.IsLate && comBehavior.InvokeType == InvokeMode.Static, "dynamic display must not change its source invoking");
            }
            finally {
                comBehavior.Tracker.Clear();
            }
        }
        Check(dispatch.ReferenceCount == 1, "debugger COM reference balance");
        Console.WriteLine("PASS: debugger enum/int values, typed wrappers, static/late/fallback calls and collection invoking.");
    }

    public static void RunLive() {
        using var app = Application.Create("InDesign.Application");
        try {
            Console.WriteLine($"InvokeType={app.ComBehavior!.InvokeType}, IsLate={app.IsLate}");
            foreach (string name in new[] { "ActiveScriptUndoMode", "ActiveWindow", "AlignDistributePreferences", "AllCellStyles", "AllCharacterStyles", "AllObjectStyles", "AllParagraphStyles" }) {
                object node = CreateNode(app, name);
                object? value = NodeType.GetProperty("Value")!.GetValue(node);
                string? typeName = (string?)NodeType.GetProperty("TypeName")!.GetValue(node);
                Console.WriteLine($"{name}: {value?.GetType().FullName ?? "null"}, {typeName}, value={value}");
                Type declaredType = typeof(Application).GetProperty(name)!.PropertyType;
                Check(declaredType.IsInstanceOfType(value), $"{name}: debugger lost the declared type {declaredType}");
                Check(typeName != null && !typeName.Contains("[late]", StringComparison.Ordinal), $"{name}: unexpected late invoking in static view");
                if (value is ComProxy proxy)
                    Console.WriteLine($"  IsLate={proxy.IsLate}, Registry={proxy.ComBehavior?.InvokeType}");
            }
            Type dynamicNodeType = typeof(ComProxy).Assembly.GetType("AdobeAdapter.ComPropertyNode", throwOnError: true)!;
            object dynamicNode = Activator.CreateInstance(dynamicNodeType, [app, "ActiveScriptUndoMode"])!;
            object? dynamicValue = dynamicNodeType.GetProperty("Value")!.GetValue(dynamicNode);
            Check(dynamicValue is int, "dynamic display must retain the raw COM value");
            Console.WriteLine($"_DynamicDisplay.ActiveScriptUndoMode: {dynamicValue} (int [late], raw COM enum value)");
        }
        finally {
            app.ComBehavior!.Tracker.Clear();
        }
    }

    private static object CreateNode(ComProxy target, string name) {
        Type viewType = typeof(ComProxy).Assembly.GetType("AdobeAdapter.ComProxyDebugView", throwOnError: true)!;
        MethodInfo createNodes = viewType.GetMethod("CreateGeneratedPropertyNodes", BindingFlags.Static | BindingFlags.NonPublic)!;
        var nodes = (Array)createNodes.Invoke(null, [target])!;
        string[] names = nodes.Cast<object>().Select(node => (string)NodeType.GetProperty("Name")!.GetValue(node)!).ToArray();
        Check(names.SequenceEqual(names.OrderBy(value => value, StringComparer.OrdinalIgnoreCase)), "debugger properties must remain sorted");
        return nodes.Cast<object>().Single(node => (string?)NodeType.GetProperty("Name")!.GetValue(node) == name);
    }

    private static object? ReadValue(object node) => NodeType.GetProperty("Value")!.GetValue(node);

    private static void CheckNode(ComProxy target, string name, object expected, string binding) {
        object node = CreateNode(target, name);
        object? actual = ReadValue(node);
        Check(Equals(actual, expected), $"{name}: expected {expected} ({expected.GetType()}), got {actual} ({actual?.GetType()})");
        string expectedType = expected is int ? "int" : expected.GetType().FullName!;
        Check((string?)NodeType.GetProperty("TypeName")!.GetValue(node) == expectedType + binding, $"{name}: incorrect debugger invoking/type");
    }

    private static void CheckCollectionItem(Objects collection, DebuggerDispatchStub dispatch, int expectedId, string binding) {
        Type type = typeof(ComProxy).Assembly.GetType("AdobeAdapter.ComCollectionItemNode", throwOnError: true)!;
        object node = Activator.CreateInstance(type, [collection, 1, false])!;
        Check((int?)type.GetProperty("Value")!.GetValue(node) == 42, "collection item value");
        Check((string?)type.GetProperty("TypeName")!.GetValue(node) == "int" + binding, $"collection indexer invoking for DISPID {expectedId}");
        Check(dispatch.LastInvokedId == expectedId, "collection indexer must honor invoking mode");
    }

    private static void Check(bool condition, string message) {
        if (!condition)
            throw new InvalidOperationException(message);
    }
}
