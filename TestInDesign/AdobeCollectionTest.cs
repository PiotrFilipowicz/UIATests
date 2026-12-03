using System;
using System.Collections;
using System.Collections.Generic;
#if NETFRAMEWORK
using System.Diagnostics;
using System.Reflection;
#endif

namespace Adapter.Adobe.InDesign;

internal static class AdobeCollectionTests {
#if !NETFRAMEWORK
    public static void Run() {}
#else
    public static void Run() {
        Check(typeof(Objects).BaseType == typeof(ComProxies), "Objects must derive from ComProxies");
        Check(typeof(Objects<MotionPreset>).BaseType == typeof(Objects), "Objects<T> must derive from Objects");
        Check(typeof(MotionPresets).BaseType == typeof(Objects<MotionPreset>), "typed collection base");
        Check(typeof(ArticleChildren).BaseType == typeof(Objects), "untyped collection base");
        Check(typeof(IEnumerable<MotionPreset>).IsAssignableFrom(typeof(MotionPresets)), "typed enumeration");
        Check(typeof(IEnumerable).IsAssignableFrom(typeof(MotionPresets)), "non-generic enumeration");
        Check(typeof(Objects).GetMethod("Add") == null, "base Objects must not expose Add");
        Check(typeof(Words).GetMethod("Add") == null, "Words must not inherit Add");
        CheckReturnType(typeof(Documents), "Add", typeof(Document), typeof(bool?), typeof(DocumentPreset));

        CheckReturnType(typeof(Objects), "ItemByID", typeof(ComProxy), typeof(int));
        CheckReturnType(typeof(Objects<MotionPreset>), "ItemByID", typeof(MotionPreset), typeof(int));
        CheckReturnType(typeof(Objects<MotionPreset>), "FirstItem", typeof(MotionPreset));
        CheckReturnType(typeof(Objects<MotionPreset>), "LastItem", typeof(MotionPreset));
        CheckReturnType(typeof(Objects<MotionPreset>), "MiddleItem", typeof(MotionPreset));
        CheckReturnType(typeof(Objects<MotionPreset>), "AnyItem", typeof(MotionPreset));
        CheckReturnType(typeof(Objects<MotionPreset>), "PreviousItem", typeof(MotionPreset), typeof(object));
        CheckReturnType(typeof(Objects<MotionPreset>), "NextItem", typeof(MotionPreset), typeof(object));
        CheckReturnType(typeof(Objects<MotionPreset>), "ItemByRange", typeof(Objects), typeof(object), typeof(object));
        CheckReturnType(typeof(Objects), "Remove", typeof(void), typeof(int));

        PropertyInfo? indexer = typeof(Objects<MotionPreset>).GetProperty("Indexer", [typeof(int)]);
        Check(indexer?.PropertyType == typeof(MotionPreset), "typed indexer");
        Check(typeof(Objects).GetProperty("Count")?.GetMethod?.GetBaseDefinition().DeclaringType == typeof(ComProxies), "Count override");

        var viewAttribute = typeof(MotionPresets).GetCustomAttribute<DebuggerTypeProxyAttribute>(inherit: false);
        Type? viewType = viewAttribute == null ? null : Type.GetType(viewAttribute.ProxyTypeName);
        Check(viewType?.GetConstructor([typeof(ComProxies)]) != null, "typed debugger view constructor");
        Check(typeof(ComProxies).Assembly.GetType($"{typeof(ComProxy).Namespace}.ComProxiesAdobe") == null, "obsolete Adobe base type");

        using Application missingApplication = Application.GetMissing();
        using Application anotherMissingApplication = Application.GetMissing();
        Check(missingApplication.IsMissing && missingApplication.ComPointer == IntPtr.Zero, "typed missing application");
        Check(!ReferenceEquals(missingApplication, anotherMissingApplication), "missing wrappers must not share mutable state");
        using Objects<MotionPreset> missingObjects = Objects<MotionPreset>.GetMissing();
        Check(missingObjects.IsMissing, "typed missing Objects");
        using MotionPresets missing = MotionPresets.GetMissing();
        Check(missing.IsMissing, "missing collection state");
        Check(!missing.TryGetValue(1, out MotionPreset _) && !missing.Exists(1), "missing collection lookup");
        object? view = Activator.CreateInstance(viewType!, [missing]);
        Check((bool?)viewType!.GetProperty("IsMissing")?.GetValue(view) == true, "debugger missing state");
        Console.WriteLine("PASS: Adobe collection hierarchy, typed API, missing state and debugger view.");
    }

    private static void CheckReturnType(Type type, string name, Type expected, params Type[] parameters) {
        MethodInfo? method = type.GetMethod(name, parameters);
        Check(method?.ReturnType == expected, $"{type.Name}.{name} return type");
    }

    private static void Check(bool condition, string message) {
        if (!condition)
            throw new InvalidOperationException(message);
    }
#endif
}