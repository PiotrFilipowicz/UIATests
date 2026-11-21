using System;
using System.Collections.Generic;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Runtime.Versioning;
using System.Text;

[assembly: SupportedOSPlatform("windows")]

namespace InDesignComInspector {
    // =========================================================================
    // COM INTERFACES AND BINARY SIGNATURES
    // =========================================================================
    [Guid("B196B283-BAB4-101A-B69C-00AA00341D07")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    [ComImport]
    public interface IProvideClassInfo { [PreserveSig] int GetClassInfo(out ITypeInfo ppTI); }

    [Guid("00020400-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    [ComImport]
    public interface IDispatch {
        [PreserveSig] int GetTypeInfoCount(out uint count);
        [PreserveSig] int GetTypeInfo(uint index, uint lcid, out ITypeInfo typeInfo);
    }

    // =========================================================================
    // METADATA INSPECTOR
    // =========================================================================
    public class Program {
        public static void Main(string[] args) {
            Console.OutputEncoding = Encoding.UTF8;
            bool msoMode = Array.Exists(args, argument =>
                argument.Equals("--mso", StringComparison.OrdinalIgnoreCase));
            Console.ForegroundColor = ConsoleColor.Cyan;
            Console.WriteLine("================================================================");
            Console.WriteLine(msoMode
                ? "          MICROSOFT OFFICE COM METADATA VERIFICATION          "
                : "        INDESIGN COM METADATA INSPECTOR       ");
            Console.WriteLine("================================================================");
            Console.ResetColor();

            if (msoMode) {
                VerifyMicrosoftOfficeTypeLibrary();
                return;
            }

            object? indesignApp = null;
            try {
                Type? idType = Type.GetTypeFromProgID("InDesign.Application");
                if (idType == null) {
                    Console.ForegroundColor = ConsoleColor.Red;
                    Console.WriteLine("[ERROR] ProgID 'InDesign.Application' was not found in the system registry.");
                    Console.ResetColor();
                    return;
                }

                indesignApp = Activator.CreateInstance(idType);
                if (indesignApp == null)
                    return;

                if (TryGetTypeInfo(indesignApp, out ITypeInfo? typeInfo) && typeInfo != null) {
                    try {
                        TypeLibraryVerifier.Verify(typeInfo);
                        if (Array.Exists(args, argument => argument.Equals("--details", StringComparison.OrdinalIgnoreCase)))
                            InspectAndRenderMetadata(typeInfo);
                        else
                            ListCollections(typeInfo);
                    }
                    finally {
                        Marshal.ReleaseComObject(typeInfo);
                    }
                }
            }
            catch (Exception ex) {
                Console.WriteLine($"\n[CRITICAL EXCEPTION]: {ex.Message}");
            }
            finally {
                if (indesignApp != null)
                    Marshal.ReleaseComObject(indesignApp);
            }
        }

        private static void VerifyMicrosoftOfficeTypeLibrary() {
            object? excelApplication = null;
            object? commandBars = null;

            try {
                Type? excelType = Type.GetTypeFromProgID("Excel.Application");
                if (excelType == null) {
                    Console.ForegroundColor = ConsoleColor.Red;
                    Console.WriteLine("[ERROR] ProgID 'Excel.Application' was not found in the system registry.");
                    Console.ResetColor();
                    return;
                }

                excelApplication = Activator.CreateInstance(excelType);
                if (excelApplication == null)
                    throw new InvalidOperationException("Failed to create an Excel instance.");

                commandBars = excelApplication.GetType().InvokeMember(
                    "CommandBars",
                    BindingFlags.GetProperty,
                    binder: null,
                    target: excelApplication,
                    args: null);

                if (commandBars == null)
                    throw new InvalidOperationException("Excel.Application.CommandBars returned null.");

                Console.WriteLine("[INFO] Runtime source: Excel.Application.CommandBars.");
                if (TryGetTypeInfo(commandBars, out ITypeInfo? typeInfo) && typeInfo != null) {
                    try {
                        TypeLibraryVerifier.Verify(typeInfo);
                    }
                    finally {
                        Marshal.ReleaseComObject(typeInfo);
                    }
                }
            }
            catch (Exception ex) {
                Console.WriteLine($"\n[CRITICAL EXCEPTION]: {ex.Message}");
            }
            finally {
                if (excelApplication != null) {
                    try {
                        excelApplication.GetType().InvokeMember(
                            "Quit",
                            BindingFlags.InvokeMethod,
                            binder: null,
                            target: excelApplication,
                            args: null);
                    }
                    catch (Exception ex) {
                        Console.WriteLine($"[WARNING] Failed to close the Excel instance created by this tool: {ex.Message}");
                    }
                }

                if (commandBars != null && Marshal.IsComObject(commandBars))
                    Marshal.ReleaseComObject(commandBars);
                if (excelApplication != null && Marshal.IsComObject(excelApplication))
                    Marshal.ReleaseComObject(excelApplication);
            }
        }

        private static bool TryGetTypeInfo(object comObject, out ITypeInfo? typeInfo) {
            typeInfo = null;

            if (comObject is IProvideClassInfo classInfoProvider) {
                int hr = classInfoProvider.GetClassInfo(out ITypeInfo classInfo);
                if (hr >= 0 && classInfo != null) {
                    Console.WriteLine("[INFO] Retrieved metadata through IProvideClassInfo::GetClassInfo.");
                    typeInfo = classInfo;
                    return true;
                }

                Console.WriteLine($"[INFO] IProvideClassInfo::GetClassInfo returned HRESULT 0x{hr:X8}.");
            }
            else {
                Console.WriteLine("[INFO] The object does not expose IProvideClassInfo; trying IDispatch.");
            }

            if (comObject is not IDispatch dispatch) {
                Console.WriteLine("[ERROR] The object does not expose IDispatch either.");
                return false;
            }

            int countHr = dispatch.GetTypeInfoCount(out uint count);
            if (countHr < 0 || count == 0) {
                Console.WriteLine($"[ERROR] IDispatch::GetTypeInfoCount returned HRESULT 0x{countHr:X8}, count={count}.");
                return false;
            }

            int typeInfoHr = dispatch.GetTypeInfo(0, 0, out ITypeInfo dispatchTypeInfo);
            if (typeInfoHr < 0 || dispatchTypeInfo == null) {
                Console.WriteLine($"[ERROR] IDispatch::GetTypeInfo returned HRESULT 0x{typeInfoHr:X8}.");
                return false;
            }

            Console.WriteLine("[INFO] Retrieved metadata through IDispatch::GetTypeInfo.");
            typeInfo = dispatchTypeInfo;
            return true;
        }

        private const int NewEnumDispId = -4;
        private const int AddDispId = 1668441452;
        private const int CountDispId = 1668183141;
        private const int ItemDispId = 0;

        private static void ListCollections(ITypeInfo rootTypeInfo) {
            rootTypeInfo.GetContainingTypeLib(out ITypeLib typeLibrary, out _);
            var collections = new List<(string Collection, string Element)>();

            try {
                int typeCount = typeLibrary.GetTypeInfoCount();
                HashSet<string> knownObjectTypes = ReadKnownObjectTypes(typeLibrary, typeCount);
                for (int index = 0; index < typeCount; index++) {
                    typeLibrary.GetTypeInfoType(index, out TYPEKIND typeKind);
                    if (typeKind is not (TYPEKIND.TKIND_DISPATCH or TYPEKIND.TKIND_INTERFACE))
                        continue;

                    typeLibrary.GetTypeInfo(index, out ITypeInfo candidate);
                    try {
                        if (TryReadCollection(candidate, knownObjectTypes, out string collectionName, out string elementName))
                            collections.Add((collectionName, elementName));
                    }
                    finally {
                        Marshal.ReleaseComObject(candidate);
                    }
                }
            }
            finally {
                Marshal.ReleaseComObject(typeLibrary);
            }

            collections.Sort((left, right) =>
                StringComparer.OrdinalIgnoreCase.Compare(left.Collection, right.Collection));

            int nameWidth = Math.Max("COLLECTION".Length, collections.Count == 0
                ? 0
                : collections.Max(collection => collection.Collection.Length));

            Console.ForegroundColor = ConsoleColor.Yellow;
            Console.WriteLine($"\n{"COLLECTION".PadRight(nameWidth)}  ELEMENT");
            Console.WriteLine($"{new string('─', nameWidth)}  {new string('─', 32)}");
            Console.ResetColor();

            foreach ((string collection, string element) in collections)
                Console.WriteLine($"{collection.PadRight(nameWidth)}  {element}");

            Console.ForegroundColor = ConsoleColor.Cyan;
            Console.WriteLine($"\n[COMPLETE] Found {collections.Count} collections.");
            Console.ResetColor();
        }

        private static HashSet<string> ReadKnownObjectTypes(ITypeLib typeLibrary, int typeCount) {
            var result = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            for (int index = 0; index < typeCount; index++) {
                typeLibrary.GetTypeInfoType(index, out TYPEKIND typeKind);
                if (typeKind is not (TYPEKIND.TKIND_DISPATCH or TYPEKIND.TKIND_INTERFACE or TYPEKIND.TKIND_COCLASS))
                    continue;

                typeLibrary.GetTypeInfo(index, out ITypeInfo typeInfo);
                try {
                    result.Add(GetTypeInfoName(typeInfo).TrimStart('_'));
                }
                finally {
                    Marshal.ReleaseComObject(typeInfo);
                }
            }

            return result;
        }

        private static bool TryReadCollection(
            ITypeInfo typeInfo,
            HashSet<string> knownObjectTypes,
            out string collectionName,
            out string elementName) {

            collectionName = GetTypeInfoName(typeInfo).TrimStart('_');
            elementName = "<unknown>";
            typeInfo.GetTypeAttr(out nint pTypeAttr);
            if (pTypeAttr == nint.Zero)
                return false;

            bool hasNewEnum = false;
            bool hasCount = false;
            bool hasItem = false;
            string? addElement = null;
            string? typedItemElement = null;

            try {
                TYPEATTR attributes = Marshal.PtrToStructure<TYPEATTR>(pTypeAttr);
                for (int functionIndex = 0; functionIndex < attributes.cFuncs; functionIndex++) {
                    typeInfo.GetFuncDesc(functionIndex, out nint pFunction);
                    if (pFunction == nint.Zero)
                        continue;

                    try {
                        FUNCDESC function = Marshal.PtrToStructure<FUNCDESC>(pFunction);
                        string memberName = GetMemberName(typeInfo, function.memid);

                        hasNewEnum |= function.memid == NewEnumDispId || memberName.Equals("_NewEnum", StringComparison.OrdinalIgnoreCase);
                        hasCount |= function.memid == CountDispId || memberName.Equals("Count", StringComparison.OrdinalIgnoreCase);
                        hasItem |= function.memid == ItemDispId && memberName.Equals("Item", StringComparison.OrdinalIgnoreCase);

                        if ((function.memid == AddDispId || memberName.Equals("Add", StringComparison.OrdinalIgnoreCase)) &&
                            TryGetObjectTypeName(typeInfo, function.elemdescFunc.tdesc, out string? addedType)) {
                            addElement ??= addedType;
                        }

                        if (function.memid == ItemDispId &&
                            TryGetObjectTypeName(typeInfo, function.elemdescFunc.tdesc, out string? itemType)) {
                            typedItemElement ??= itemType;
                        }
                    }
                    finally {
                        typeInfo.ReleaseFuncDesc(pFunction);
                    }
                }
            }
            finally {
                typeInfo.ReleaseTypeAttr(pTypeAttr);
            }

            if (!hasNewEnum || !hasCount || !hasItem)
                return false;

            elementName = addElement
                ?? typedItemElement
                ?? InferElementTypeFromCollectionName(collectionName, knownObjectTypes)
                ?? "<unknown — no typed Add method>";
            return true;
        }

        private static string? InferElementTypeFromCollectionName(
            string collectionName,
            HashSet<string> knownObjectTypes) {

            var candidates = new List<string>();

            if (collectionName.EndsWith("Children", StringComparison.OrdinalIgnoreCase))
                candidates.Add(collectionName[..^8] + "Child");

            if (collectionName.EndsWith("Matrices", StringComparison.OrdinalIgnoreCase))
                candidates.Add(collectionName[..^8] + "Matrix");

            if (collectionName.EndsWith("ies", StringComparison.OrdinalIgnoreCase) && collectionName.Length > 3)
                candidates.Add(collectionName[..^3] + "y");

            if (collectionName.EndsWith("ves", StringComparison.OrdinalIgnoreCase) && collectionName.Length > 3) {
                candidates.Add(collectionName[..^3] + "f");
                candidates.Add(collectionName[..^3] + "fe");
            }

            if (collectionName.EndsWith("es", StringComparison.OrdinalIgnoreCase) && collectionName.Length > 2)
                candidates.Add(collectionName[..^2]);

            if (collectionName.EndsWith('s') && collectionName.Length > 1)
                candidates.Add(collectionName[..^1]);

            return candidates.Find(knownObjectTypes.Contains);
        }

        private static string GetMemberName(ITypeInfo typeInfo, int memberId) {
            var names = new string[1];
            typeInfo.GetNames(memberId, names, names.Length, out int count);
            return count > 0 && !string.IsNullOrWhiteSpace(names[0]) ? names[0] : string.Empty;
        }

        private static bool TryGetObjectTypeName(ITypeInfo owner, TYPEDESC descriptor, out string? typeName) {
            ushort rawType = unchecked((ushort)descriptor.vt);
            VarEnum type = (VarEnum)(rawType & 0x0FFF);

            if (type is VarEnum.VT_PTR or VarEnum.VT_SAFEARRAY) {
                if (descriptor.lpValue != nint.Zero)
                    return TryGetObjectTypeName(owner, Marshal.PtrToStructure<TYPEDESC>(descriptor.lpValue), out typeName);

                typeName = null;
                return false;
            }

            if (type != VarEnum.VT_USERDEFINED) {
                typeName = null;
                return false;
            }

            int referenceHandle = unchecked((int)descriptor.lpValue.ToInt64());
            owner.GetRefTypeInfo(referenceHandle, out ITypeInfo referencedType);
            referencedType.GetTypeAttr(out nint pReferencedAttributes);
            if (pReferencedAttributes == nint.Zero) {
                typeName = null;
                return false;
            }

            try {
                TYPEATTR attributes = Marshal.PtrToStructure<TYPEATTR>(pReferencedAttributes);
                if (attributes.typekind is not (TYPEKIND.TKIND_DISPATCH or TYPEKIND.TKIND_INTERFACE or TYPEKIND.TKIND_COCLASS)) {
                    typeName = null;
                    return false;
                }

                typeName = GetTypeInfoName(referencedType).TrimStart('_');
                return true;
            }
            finally {
                referencedType.ReleaseTypeAttr(pReferencedAttributes);
            }
        }

        private sealed record ReferencedType(string Name, string Relation, ITypeInfo TypeInfo);

        private static void InspectAndRenderMetadata(ITypeInfo rootTypeInfo) {
            var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            InspectTypeInfo(rootTypeInfo, "IDispatch::GetTypeInfo", 0, visited);
            Console.ForegroundColor = ConsoleColor.Cyan;
            Console.WriteLine($"\n[COMPLETE] Recursively inspected {visited.Count} unique COM types.");
            Console.ResetColor();
        }

        private static void InspectTypeInfo(ITypeInfo typeInfo, string relation, int depth, HashSet<string> visited) {
            typeInfo.GetTypeAttr(out nint pTypeAttr);
            if (pTypeAttr == nint.Zero)
                throw new InvalidOperationException("ITypeInfo::GetTypeAttr returned a null pointer.");

            var referencedTypes = new List<ReferencedType>();
            string indent = new(' ', depth * 2);

            try {
                TYPEATTR attr = Marshal.PtrToStructure<TYPEATTR>(pTypeAttr);
                string typeName = GetTypeInfoName(typeInfo);
                string identity = attr.guid != Guid.Empty
                    ? attr.guid.ToString("D")
                    : $"{attr.typekind}:{typeName}";

                if (!visited.Add(identity)) {
                    Console.ForegroundColor = ConsoleColor.DarkGray;
                    Console.WriteLine($"{indent}↩ {typeName} — already visited ({relation})");
                    Console.ResetColor();
                    return;
                }

                Console.ForegroundColor = ConsoleColor.Green;
                Console.WriteLine($"\n{indent}┌─ TYPE: {typeName} [{attr.typekind}] — {relation}");
                Console.ResetColor();
                Console.WriteLine($"{indent}├─ GUID: {{{attr.guid}}}");
                Console.WriteLine($"{indent}├─ Functions: {attr.cFuncs}, implemented types: {attr.cImplTypes}");
                Console.WriteLine($"{indent}└─ Vtable size: {attr.cbSizeVft} B ({attr.cbSizeVft / IntPtr.Size} slots of {IntPtr.Size} B each)");

                if (attr.typekind == TYPEKIND.TKIND_DISPATCH) {
                    Console.ForegroundColor = ConsoleColor.DarkYellow;
                    Console.WriteLine($"{indent}   Native slots: IUnknown 0–2, IDispatch 3–6; FUNC_DISPATCH members use slot 6 (Invoke).");
                    Console.ResetColor();
                }

                for (int i = 0; i < attr.cFuncs; i++) {
                    typeInfo.GetFuncDesc(i, out nint pFuncDesc);
                    if (pFuncDesc == nint.Zero)
                        continue;

                    try {
                        FUNCDESC funcDesc = Marshal.PtrToStructure<FUNCDESC>(pFuncDesc);
                        int maxNames = funcDesc.cParams + 1;
                        string[] names = new string[maxNames];
                        typeInfo.GetNames(funcDesc.memid, names, maxNames, out int nameCount);

                        string memberName = nameCount > 0 ? names[0] : $"Unknown_DISPID_{funcDesc.memid}";
                        string returnType = DescribeType(typeInfo, funcDesc.elemdescFunc.tdesc, referencedTypes, $"return value of {typeName}.{memberName}");
                        string nativeEntry = DescribeNativeEntry(funcDesc);
                        string hidden = ((FUNCFLAGS)funcDesc.wFuncFlags & FUNCFLAGS.FUNCFLAG_FHIDDEN) != 0 ? " [HIDDEN]" : "";

                        Console.ForegroundColor = GetColorForInvokeKind(funcDesc.invkind);
                        Console.Write($"{indent}   • {nativeEntry,-36}");
                        Console.ForegroundColor = ConsoleColor.Gray;
                        Console.Write($" {returnType} ");
                        Console.ForegroundColor = ConsoleColor.Magenta;
                        Console.Write(memberName);
                        Console.ForegroundColor = ConsoleColor.DarkGray;
                        Console.WriteLine($" [{TranslateInvokeKind(funcDesc.invkind)}]{hidden}");
                        Console.ResetColor();

                        for (int paramIndex = 0; paramIndex < funcDesc.cParams; paramIndex++) {
                            nint pElemDesc = funcDesc.lprgelemdescParam + paramIndex * Marshal.SizeOf<ELEMDESC>();
                            ELEMDESC elemDesc = Marshal.PtrToStructure<ELEMDESC>(pElemDesc);
                            string parameterType = DescribeType(typeInfo, elemDesc.tdesc, null, null);
                            string parameterName = paramIndex + 1 < nameCount ? names[paramIndex + 1] : $"arg{paramIndex}";
                            string parameterFlags = FormatParamFlags(elemDesc.desc.paramdesc.wParamFlags);
                            Console.WriteLine($"{indent}       └─ {parameterName}: {parameterType}{parameterFlags}");
                        }
                    }
                    finally {
                        typeInfo.ReleaseFuncDesc(pFuncDesc);
                    }
                }

                for (int i = 0; i < attr.cImplTypes; i++) {
                    typeInfo.GetRefTypeOfImplType(i, out int referenceHandle);
                    typeInfo.GetRefTypeInfo(referenceHandle, out ITypeInfo implementedType);
                    AddReferencedType(referencedTypes, $"implemented by {typeName}", implementedType);
                }
            }
            finally {
                typeInfo.ReleaseTypeAttr(pTypeAttr);
            }

            foreach (ReferencedType referenced in referencedTypes) {
                InspectTypeInfo(referenced.TypeInfo, referenced.Relation, depth + 1, visited);
            }
        }

        private static string DescribeNativeEntry(FUNCDESC descriptor) {
            if (descriptor.funckind == FUNCKIND.FUNC_DISPATCH)
                return $"IDispatch::Invoke[6], DISPID={descriptor.memid}";

            int byteOffset = descriptor.oVft;
            return $"vtable[{byteOffset / IntPtr.Size}], +0x{byteOffset:X} ({descriptor.funckind})";
        }

        private static string DescribeType(
            ITypeInfo owner,
            TYPEDESC descriptor,
            List<ReferencedType>? referencedTypes,
            string? relation) {

            ushort rawType = unchecked((ushort)descriptor.vt);
            bool isByRef = (rawType & (ushort)VarEnum.VT_BYREF) != 0;
            bool isArray = (rawType & (ushort)VarEnum.VT_ARRAY) != 0;
            VarEnum type = (VarEnum)(rawType & 0x0FFF);

            string result = type switch {
                VarEnum.VT_PTR => descriptor.lpValue == nint.Zero
                    ? "void*"
                    : DescribeType(owner, Marshal.PtrToStructure<TYPEDESC>(descriptor.lpValue), referencedTypes, relation) + "*",
                VarEnum.VT_SAFEARRAY => descriptor.lpValue == nint.Zero
                    ? "SAFEARRAY"
                    : $"SAFEARRAY<{DescribeType(owner, Marshal.PtrToStructure<TYPEDESC>(descriptor.lpValue), referencedTypes, relation)}>",
                VarEnum.VT_USERDEFINED => DescribeUserDefinedType(owner, descriptor.lpValue, referencedTypes, relation),
                VarEnum.VT_EMPTY => "void",
                VarEnum.VT_I2 => "Int16",
                VarEnum.VT_I4 or VarEnum.VT_INT => "Int32",
                VarEnum.VT_UI4 or VarEnum.VT_UINT => "UInt32",
                VarEnum.VT_I8 => "Int64",
                VarEnum.VT_UI8 => "UInt64",
                VarEnum.VT_R4 => "Single",
                VarEnum.VT_R8 => "Double",
                VarEnum.VT_BSTR or VarEnum.VT_LPSTR or VarEnum.VT_LPWSTR => "String",
                VarEnum.VT_BOOL => "Boolean",
                VarEnum.VT_VARIANT => "Variant",
                VarEnum.VT_DISPATCH => "IDispatch",
                VarEnum.VT_UNKNOWN => "IUnknown",
                VarEnum.VT_HRESULT => "HRESULT",
                VarEnum.VT_VOID => "void",
                _ => type.ToString()
            };

            if (isArray && type != VarEnum.VT_SAFEARRAY)
                result += "[]";
            if (isByRef)
                result += "&";
            return result;
        }

        private static string DescribeUserDefinedType(
            ITypeInfo owner,
            nint referenceValue,
            List<ReferencedType>? referencedTypes,
            string? relation) {

            int referenceHandle = unchecked((int)referenceValue.ToInt64());
            owner.GetRefTypeInfo(referenceHandle, out ITypeInfo referencedType);
            string name = GetTypeInfoName(referencedType);
            if (referencedTypes != null && relation != null)
                AddReferencedType(referencedTypes, relation, referencedType);
            return name;
        }

        private static void AddReferencedType(List<ReferencedType> references, string relation, ITypeInfo typeInfo) {
            string name = GetTypeInfoName(typeInfo);
            if (!references.Exists(reference =>
                    string.Equals(reference.Name, name, StringComparison.OrdinalIgnoreCase))) {
                references.Add(new ReferencedType(name, relation, typeInfo));
            }
        }

        private static string GetTypeInfoName(ITypeInfo typeInfo) {
            typeInfo.GetDocumentation(-1, out string name, out _, out _, out _);
            return string.IsNullOrWhiteSpace(name) ? "<unnamed type>" : name;
        }

        private static string TranslateInvokeKind(INVOKEKIND invokeKind) => invokeKind switch {
            INVOKEKIND.INVOKE_FUNC => "Method/Function",
            INVOKEKIND.INVOKE_PROPERTYGET => "Property GET",
            INVOKEKIND.INVOKE_PROPERTYPUT => "Property PUT",
            INVOKEKIND.INVOKE_PROPERTYPUTREF => "Property PUT_REF",
            _ => "Unknown"
        };
        private static string FormatParamFlags(PARAMFLAG flags) {
            if (flags == PARAMFLAG.PARAMFLAG_NONE)
                return "";
            var sb = new System.Text.StringBuilder(" [");
            if ((flags & PARAMFLAG.PARAMFLAG_FIN) != 0)
                sb.Append("In,");
            if ((flags & PARAMFLAG.PARAMFLAG_FOUT) != 0)
                sb.Append("Out,");
            if ((flags & PARAMFLAG.PARAMFLAG_FOPT) != 0)
                sb.Append("Optional,");
            if (sb[^1] == ',')
                sb.Length--;
            sb.Append(']');
            return sb.ToString();
        }
        private static ConsoleColor GetColorForInvokeKind(INVOKEKIND invokeKind) => invokeKind switch {
            INVOKEKIND.INVOKE_FUNC => ConsoleColor.Blue,
            INVOKEKIND.INVOKE_PROPERTYGET => ConsoleColor.Green,
            _ => ConsoleColor.DarkYellow
        };
    }
}
