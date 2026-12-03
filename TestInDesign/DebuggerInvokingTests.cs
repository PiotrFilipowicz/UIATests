using System;
using System.Linq;
using System.Reflection;
using Adapter.Adobe;
using UiaAdapter.ComRuntime;

namespace Adapter.Adobe.InDesign;

internal static class DebuggerInvokingTests {
#if !NETFRAMEWORK
    public static void Run() {
    }
#else
    public static void Run() {
        RunInterop();
        RunCom();
        RunLive();
        AdobeCollectionTests.Run();
    }

    private static readonly string RuntimeNs = typeof(ComProxy).Namespace!;
    private static readonly Type NodeType = typeof(ComProxy).Assembly.GetType($"{RuntimeNs}.ComGeneratedPropertyNode", throwOnError: true)!;
    private static readonly Type ScalarNodeType = typeof(ComProxy).Assembly.GetType($"{RuntimeNs}.ComGeneratedScalarPropertyNode", throwOnError: true)!;

    public static void RunInterop() {
        const int undoModeId = 1129534797;
        using var dispatch = new DebuggerDispatchStub();
        Check(ComStubOps.QueryInterface(dispatch.Pointer, in ComStubOps.IID_IDispatch, out IntPtr pointer) == 0, "QueryInterface result");
        Check(pointer == dispatch.Pointer && dispatch.ReferenceCount == 2, "QueryInterface pointer and reference");
        Check(ComStubOps.AddRef(pointer) == 3, "AddRef reference count");
        Check(ComStubOps.Release(pointer) == 2, "Release reference count");
        Check(ComStubOps.Release(pointer) == 1, "QueryInterface reference released");

        using (var app = new Application(dispatch.Pointer)) {
            app.ComBehavior!.Tracker.GetCheckPoint();
            try {
                Check(!ComObjectExtensions.TryGetComTypeIdentity(app, out _, out _), "stub must not expose type information");

                object staticValue = ComInvoker.DirectGet(app, "ActiveScriptUndoMode", InvokeMode.Static, undoModeId, false, "");
                Check(Equals(staticValue, (int)idUndoModes.idScriptRequest), "static dispatch value");
                Check(dispatch.LastInvokedId == undoModeId && dispatch.LookupCount == 0, "static dispatch identifier");

                object lateValue = ComInvoker.DirectGet(app, "ActiveScriptUndoMode", InvokeMode.Late, undoModeId, false, "");
                Check(Equals(lateValue, (int)idUndoModes.idScriptRequest), "late dispatch value");
                Check(dispatch.LastInvokedId == DebuggerDispatchStub.DynamicUndoModeId && dispatch.LookupCount > 0, "late dispatch identifier");

                dispatch.RejectStatic = true;
                object fallbackValue = ComInvoker.DirectGet(app, "ActiveScriptUndoMode", InvokeMode.Static, undoModeId, false, "");
                Check(Equals(fallbackValue, (int)idUndoModes.idScriptRequest), "fallback dispatch value");
                Check(dispatch.LastInvokedId == DebuggerDispatchStub.DynamicUndoModeId && ComInvoker.InvocationContext.LastPathLabel == " [fallback]", "fallback dispatch identifier");
                dispatch.RejectStatic = false;

                using var collection = new Objects(dispatch.Pointer);
                Check(collection.Count == 1, "stub collection count");
                CheckCollectionProperty(collection.FirstItem(), dispatch, "FirstItem");
                CheckCollectionProperty(collection.LastItem(), dispatch, "LastItem");
                CheckCollectionProperty(collection.MiddleItem(), dispatch, "MiddleItem");
                CheckCollectionProperty(collection.AnyItem(), dispatch, "AnyItem");
            }
            finally {
                app.ComBehavior.Tracker.Clear();
            }
        }
        Check(dispatch.ReferenceCount == 1, "COM reference balance");
        Console.WriteLine("PASS: COM dispatch paths and Adobe collection invocation flags.");
    }

    public static void RunCom() {
        using var dispatch = new DebuggerDispatchStub();
        using (var app = new Application(dispatch.Pointer)) {
            var comBehavior = app.ComBehavior!;
            comBehavior.Tracker.GetCheckPoint();
            try {
                Check(comBehavior.InvokeType == InvokeMode.Static && !app.IsLate, "default invoking mode");
                CheckNode(app, "ActiveScriptUndoMode", idUndoModes.idScriptRequest, "");

                using var preset = new MotionPreset(app);
                CheckNode(preset, "Index", -42, "");

                object collectionNode = CreateNode(app, "AllCellStyles");
                Check(ReadValue(collectionNode) is Objects, "debugger must retain the declared Objects type without COM type info");
                var collection = (Objects)ReadValue(collectionNode)!;
                Check(ReferenceEquals(collection.ComBehavior, comBehavior) && !collection.IsLate, "invoking mode inheritance");

                comBehavior.InvokeType = InvokeMode.Late;
                CheckNode(app, "ActiveScriptUndoMode", idUndoModes.idScriptRequest, " [late]");

                comBehavior.InvokeType = InvokeMode.Static;
                dispatch.RejectStatic = true;
                CheckNode(app, "ActiveScriptUndoMode", idUndoModes.idScriptRequest, " [fallback]");
                dispatch.RejectStatic = false;

                app.IsLate = true;
                CheckNode(app, "ActiveScriptUndoMode", idUndoModes.idScriptRequest, " [late]");
                app.IsLate = false;

                Type dynamicNodeType = typeof(ComProxy).Assembly.GetType($"{RuntimeNs}.ComPropertyNode", throwOnError: true)!;
                object dynamicNode = Activator.CreateInstance(dynamicNodeType, [app, "AllCellStyles"])!;
                var dynamicCollection = (ComProxy)dynamicNodeType.GetProperty("Value")!.GetValue(dynamicNode)!;
                Check(dynamicCollection.IsLate, "dynamic display must explicitly propagate late invoking");
                Check(!app.IsLate && comBehavior.InvokeType == InvokeMode.Static, "dynamic display must not change its source invoking");
            }
            finally {
                comBehavior.Tracker.Clear();
            }
        }
        Check(dispatch.ReferenceCount == 1, "COM reference balance in RunCom");
        Console.WriteLine("PASS: debugger enum/int values, typed wrappers, static/late/fallback calls and collection invoking.");
    }

    public static void RunLive() {
        using var app = new Application();
        try {
            Console.WriteLine($"InvokeType={app.ComBehavior!.InvokeType}, IsLate={app.IsLate}");
            foreach (string name in new[] { "ActiveScriptUndoMode", "ActiveWindow", "AlignDistributePreferences", "AllCellStyles", "AllCharacterStyles", "AllObjectStyles", "AllParagraphStyles", "Colors" }) {
                object node = CreateNode(app, name);
                object? value = ReadValue(node);
                string? typeName = ReadTypeName(node);
                Console.WriteLine($"{name}: {value?.GetType().FullName ?? "null"}, {typeName}, value={value}");
                Type declaredType = typeof(Application).GetProperty(name)!.PropertyType;
                Check(declaredType.IsInstanceOfType(value), $"{name}: debugger lost the declared type {declaredType}");
                Check(typeName != null && typeName.IndexOf("[late]", StringComparison.Ordinal) < 0, $"{name}: unexpected late invoking in static view");
                if (value is ComProxy proxy)
                    Console.WriteLine($"  IsLate={proxy.IsLate}, Registry={proxy.ComBehavior?.InvokeType}");
            }

            if (app.Colors.Count > 0) {
                object firstColorNode = CreateNode(app.Colors, "FirstItem");
                object? firstColor = ReadValue(firstColorNode);
                Check(firstColor is Color c && !c.IsMissing, "Colors.FirstItem in debugger view must return Color");
            }

            Type dynamicNodeType = typeof(ComProxy).Assembly.GetType($"{RuntimeNs}.ComPropertyNode", throwOnError: true)!;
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
        Type viewType = typeof(ComProxy).Assembly.GetType($"{RuntimeNs}.ComProxyDebugView", throwOnError: true)!;
        MethodInfo createNodes = viewType.GetMethod("CreateGeneratedPropertyNodes", BindingFlags.Static | BindingFlags.NonPublic)!;
        var nodes = (Array)createNodes.Invoke(null, [target])!;
        string[] names = nodes.Cast<object>().Select(ReadName).ToArray();
        Check(names.SequenceEqual(names.OrderBy(value => value, StringComparer.OrdinalIgnoreCase)), "debugger properties must remain sorted");
        return nodes.Cast<object>().Single(node => ReadName(node) == name);
    }

    private static string ReadName(object node) => node.GetType() == ScalarNodeType
        ? (string)ScalarNodeType.GetField("_name", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(node)!
        : (string)NodeType.GetProperty("Name")!.GetValue(node)!;

    private static object? ReadValue(object node) => node.GetType() == ScalarNodeType
        ? ScalarNodeType.GetField("_value", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(node)
        : NodeType.GetProperty("Value")!.GetValue(node);

    private static string? ReadTypeName(object node) => node.GetType() == ScalarNodeType
        ? (string?)ScalarNodeType.GetField("_typeName", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(node)
        : (string?)NodeType.GetProperty("TypeName")!.GetValue(node);

    private static void CheckCollectionProperty(ComProxy item, DebuggerDispatchStub dispatch, string name) {
        using (item) {
            Check(!item.IsMissing && item.ComPointer != IntPtr.Zero, $"{name}: missing collection item");
            Check(dispatch.LastInvokeFlags == DebuggerDispatchStub.DispatchMethodOrPropertyGet, $"{name}: expected DISPATCH_METHOD | DISPATCH_PROPERTYGET flag");
        }
    }

    private static void CheckNode(ComProxy target, string name, object expected, string binding) {
        object node = CreateNode(target, name);
        object? actual = ReadValue(node);
        Check(Equals(actual, expected), $"{name}: expected {expected} ({expected.GetType()}), got {actual} ({actual?.GetType()})");
        string expectedType = expected is int ? "int" : expected.GetType().FullName!;
        Check(ReadTypeName(node) == expectedType + binding, $"{name}: incorrect debugger invoking/type");
    }

    private static void Check(bool condition, string message) {
        if (!condition)
            throw new InvalidOperationException(message);
    }

#endif
}