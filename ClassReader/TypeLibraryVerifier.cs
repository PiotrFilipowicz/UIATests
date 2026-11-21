using Microsoft.Win32;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Security.Cryptography;
using System.Text;

namespace InDesignComInspector;

internal static class TypeLibraryVerifier {
    private enum REGKIND {
        REGKIND_DEFAULT,
        REGKIND_REGISTER,
        REGKIND_NONE
    }

    [DllImport("oleaut32.dll", CharSet = CharSet.Unicode, PreserveSig = false)]
    private static extern void LoadTypeLibEx(string filePath, REGKIND registrationKind, out ITypeLib typeLibrary);

    internal static void Verify(ITypeInfo runtimeRootType) {
        runtimeRootType.GetContainingTypeLib(out ITypeLib runtimeLibrary, out _);
        ITypeLib? fileLibrary = null;

        try {
            TYPELIBATTR runtimeAttributes = ReadLibraryAttributes(runtimeLibrary);
            string filePath = ResolveRegisteredTypeLibraryPath(runtimeAttributes);
            LoadTypeLibEx(filePath, REGKIND.REGKIND_NONE, out fileLibrary);
            TYPELIBATTR fileAttributes = ReadLibraryAttributes(fileLibrary);

            Console.ForegroundColor = ConsoleColor.Yellow;
            Console.WriteLine("\n[TYPE LIBRARY VERIFICATION]");
            Console.ResetColor();
            Console.WriteLine($"  Runtime GUID : {{{runtimeAttributes.guid}}} v{runtimeAttributes.wMajorVerNum}.{runtimeAttributes.wMinorVerNum}");
            Console.WriteLine($"  File         : {filePath}");
            Console.WriteLine($"  File GUID    : {{{fileAttributes.guid}}} v{fileAttributes.wMajorVerNum}.{fileAttributes.wMinorVerNum}");

            Dictionary<string, string> runtimeTypes = BuildTypeFingerprints(runtimeLibrary);
            Dictionary<string, string> fileTypes = BuildTypeFingerprints(fileLibrary);
            var differences = CompareFingerprints(runtimeTypes, fileTypes);
            if (!LibraryAttributesMatch(runtimeAttributes, fileAttributes))
                differences.Insert(0, "The library attributes (GUID, version, LCID, SYSKIND, or flags) differ.");
            string runtimeHash = ComputeHash(runtimeTypes);
            string fileHash = ComputeHash(fileTypes);

            Console.WriteLine($"  Runtime types: {runtimeTypes.Count}");
            Console.WriteLine($"  File types   : {fileTypes.Count}");
            Console.WriteLine($"  Runtime SHA  : {runtimeHash}");
            Console.WriteLine($"  File SHA     : {fileHash}");

            if (differences.Count != 0 || !runtimeHash.Equals(fileHash, StringComparison.Ordinal)) {
                foreach (string difference in differences.Take(20))
                    Console.WriteLine($"  DIFFERENCE   : {difference}");
                Console.ForegroundColor = ConsoleColor.Red;
                Console.WriteLine($"  RESULT       : mismatch ({differences.Count} differences).");
                Console.ResetColor();
                return;
            }

            Console.ForegroundColor = ConsoleColor.Green;
            Console.WriteLine("  RESULT       : runtime metadata matches the TLB file exactly.");
            Console.ResetColor();
        }
        finally {
            if (fileLibrary != null)
                Marshal.ReleaseComObject(fileLibrary);
            Marshal.ReleaseComObject(runtimeLibrary);
        }
    }

    private static TYPELIBATTR ReadLibraryAttributes(ITypeLib typeLibrary) {
        typeLibrary.GetLibAttr(out nint pointer);
        if (pointer == nint.Zero)
            throw new InvalidOperationException("ITypeLib::GetLibAttr returned a null pointer.");

        try {
            return Marshal.PtrToStructure<TYPELIBATTR>(pointer);
        }
        finally {
            typeLibrary.ReleaseTLibAttr(pointer);
        }
    }

    private static bool LibraryAttributesMatch(TYPELIBATTR left, TYPELIBATTR right) =>
        left.guid == right.guid &&
        left.wMajorVerNum == right.wMajorVerNum &&
        left.wMinorVerNum == right.wMinorVerNum &&
        left.lcid == right.lcid &&
        left.syskind == right.syskind &&
        left.wLibFlags == right.wLibFlags;

    private static string ResolveRegisteredTypeLibraryPath(TYPELIBATTR attributes) {
        string libraryId = attributes.guid.ToString("B").ToUpperInvariant();
        string version = $"{attributes.wMajorVerNum}.{attributes.wMinorVerNum}";
        string baseKey = $@"TypeLib\{libraryId}\{version}\0";

        string? unavailableRegisteredPath = null;
        foreach (string platform in new[] { "win64", "win32" }) {
            using RegistryKey? key = Registry.ClassesRoot.OpenSubKey($@"{baseKey}\{platform}");
            if (key?.GetValue(null) is string path && !string.IsNullOrWhiteSpace(path)) {
                if (File.Exists(path))
                    return path;
                unavailableRegisteredPath ??= path;
            }
        }

        if (unavailableRegisteredPath != null) {
            string? versionDirectory = Path.GetDirectoryName(unavailableRegisteredPath);
            string? scriptingSupportDirectory = versionDirectory == null
                ? null
                : Directory.GetParent(versionDirectory)?.FullName;

            if (scriptingSupportDirectory != null && Directory.Exists(scriptingSupportDirectory)) {
                string? newestGeneratedLibrary = Directory
                    .EnumerateFiles(
                        scriptingSupportDirectory,
                        "Resources for Visual Basic.tlb",
                        SearchOption.AllDirectories)
                    .OrderByDescending(File.GetLastWriteTimeUtc)
                    .FirstOrDefault();

                if (newestGeneratedLibrary != null) {
                    Console.WriteLine($"[WARNING] The registered TLB file does not exist: {unavailableRegisteredPath}");
                    Console.WriteLine($"[INFO] Checking the latest generated TLB file: {newestGeneratedLibrary}");
                    return newestGeneratedLibrary;
                }
            }
        }

        throw new InvalidOperationException($"Could not find the path to registered type library {libraryId} v{version}.");
    }

    private static Dictionary<string, string> BuildTypeFingerprints(ITypeLib typeLibrary) {
        var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        int count = typeLibrary.GetTypeInfoCount();

        for (int index = 0; index < count; index++) {
            typeLibrary.GetTypeInfoType(index, out TYPEKIND libraryTypeKind);
            typeLibrary.GetDocumentation(index, out string libraryTypeName, out _, out _, out _);
            typeLibrary.GetTypeInfo(index, out ITypeInfo typeInfo);
            try {
                TypeFingerprint fingerprint = BuildTypeFingerprint(
                    typeInfo,
                    index,
                    libraryTypeKind,
                    libraryTypeName ?? string.Empty);
                result.Add(fingerprint.Key, fingerprint.Value);
            }
            finally {
                Marshal.ReleaseComObject(typeInfo);
            }
        }

        return result;
    }

    private sealed record TypeFingerprint(string Key, string Value);

    private static TypeFingerprint BuildTypeFingerprint(
        ITypeInfo typeInfo,
        int libraryIndex,
        TYPEKIND libraryTypeKind,
        string libraryTypeName) {
        typeInfo.GetTypeAttr(out nint attributePointer);
        if (attributePointer == nint.Zero)
            throw new InvalidOperationException("ITypeInfo::GetTypeAttr returned a null pointer.");

        try {
            TYPEATTR attributes = Marshal.PtrToStructure<TYPEATTR>(attributePointer);
            string name = GetTypeName(typeInfo);
            string key = attributes.guid != Guid.Empty
                ? attributes.guid.ToString("D")
                : $"{attributes.typekind}:{name}";
            var text = new StringBuilder();

            text.Append("TYPE|").Append(name)
                .Append('|').Append(libraryIndex)
                .Append('|').Append(libraryTypeKind)
                .Append('|').Append(libraryTypeName)
                .Append('|').Append(attributes.guid.ToString("D"))
                .Append('|').Append(attributes.typekind)
                .Append('|').Append(attributes.wTypeFlags)
                .Append('|').Append(attributes.cFuncs)
                .Append('|').Append(attributes.cVars)
                .Append('|').Append(attributes.cImplTypes)
                .Append('|').Append(attributes.cbSizeVft)
                .AppendLine();

            AppendImplementedTypes(text, typeInfo, attributes.cImplTypes);
            AppendFunctions(text, typeInfo, attributes.cFuncs);
            AppendVariables(text, typeInfo, attributes.cVars, attributes.typekind == TYPEKIND.TKIND_ENUM);
            return new TypeFingerprint(key, text.ToString());
        }
        finally {
            typeInfo.ReleaseTypeAttr(attributePointer);
        }
    }

    private static void AppendImplementedTypes(StringBuilder text, ITypeInfo owner, short count) {
        for (int index = 0; index < count; index++) {
            owner.GetRefTypeOfImplType(index, out int referenceHandle);
            owner.GetImplTypeFlags(index, out IMPLTYPEFLAGS flags);
            owner.GetRefTypeInfo(referenceHandle, out ITypeInfo referencedType);
            try {
                text.Append("IMPL|").Append(index)
                    .Append('|').Append(flags)
                    .Append('|').Append(DescribeTypeIdentity(referencedType))
                    .AppendLine();
            }
            finally {
                Marshal.ReleaseComObject(referencedType);
            }
        }
    }

    private static void AppendFunctions(StringBuilder text, ITypeInfo owner, short count) {
        for (int index = 0; index < count; index++) {
            owner.GetFuncDesc(index, out nint functionPointer);
            if (functionPointer == nint.Zero)
                throw new InvalidOperationException($"GetFuncDesc({index}) returned a null pointer.");

            try {
                FUNCDESC function = Marshal.PtrToStructure<FUNCDESC>(functionPointer);
                int nameCapacity = function.cParams + 1;
                string[] names = new string[nameCapacity];
                owner.GetNames(function.memid, names, nameCapacity, out int nameCount);

                text.Append("FUNC|").Append(index)
                    .Append('|').Append(function.memid)
                    .Append('|').Append(function.funckind)
                    .Append('|').Append(function.invkind)
                    .Append('|').Append(function.callconv)
                    .Append('|').Append(function.cParams)
                    .Append('|').Append(function.cParamsOpt)
                    .Append('|').Append(function.oVft)
                    .Append('|').Append(function.wFuncFlags)
                    .Append('|').Append(nameCount > 0 ? names[0] : string.Empty)
                    .Append('|').Append(DescribeType(owner, function.elemdescFunc.tdesc));

                for (int parameterIndex = 0; parameterIndex < function.cParams; parameterIndex++) {
                    nint parameterPointer = function.lprgelemdescParam + parameterIndex * Marshal.SizeOf<ELEMDESC>();
                    ELEMDESC parameter = Marshal.PtrToStructure<ELEMDESC>(parameterPointer);
                    text.Append("|P:")
                        .Append(parameterIndex + 1 < nameCount ? names[parameterIndex + 1] : string.Empty)
                        .Append(':').Append(DescribeType(owner, parameter.tdesc))
                        .Append(':').Append(parameter.desc.paramdesc.wParamFlags);
                }

                text.AppendLine();
            }
            finally {
                owner.ReleaseFuncDesc(functionPointer);
            }
        }
    }

    private static void AppendVariables(StringBuilder text, ITypeInfo owner, short count, bool includeConstantValue) {
        for (int index = 0; index < count; index++) {
            owner.GetVarDesc(index, out nint variablePointer);
            if (variablePointer == nint.Zero)
                throw new InvalidOperationException($"GetVarDesc({index}) returned a null pointer.");

            try {
                VARDESC variable = Marshal.PtrToStructure<VARDESC>(variablePointer);
                owner.GetDocumentation(variable.memid, out string name, out _, out _, out _);
                text.Append("VAR|").Append(index)
                    .Append('|').Append(variable.memid)
                    .Append('|').Append(variable.varkind)
                    .Append('|').Append(variable.wVarFlags)
                    .Append('|').Append(name)
                    .Append('|').Append(DescribeType(owner, variable.elemdescVar.tdesc));

                if (includeConstantValue && variable.varkind == VARKIND.VAR_CONST && variable.desc.lpvarValue != nint.Zero)
                    text.Append("|VALUE:").Append(ReadVariantConstant(variable.desc.lpvarValue));

                text
                    .AppendLine();
            }
            finally {
                owner.ReleaseVarDesc(variablePointer);
            }
        }
    }

    private static string DescribeType(ITypeInfo owner, TYPEDESC descriptor) {
        ushort rawType = unchecked((ushort)descriptor.vt);
        bool isByRef = (rawType & (ushort)VarEnum.VT_BYREF) != 0;
        bool isArray = (rawType & (ushort)VarEnum.VT_ARRAY) != 0;
        VarEnum type = (VarEnum)(rawType & 0x0FFF);

        string description = type switch {
            VarEnum.VT_PTR or VarEnum.VT_SAFEARRAY when descriptor.lpValue != nint.Zero =>
                $"{type}<{DescribeType(owner, Marshal.PtrToStructure<TYPEDESC>(descriptor.lpValue))}>",
            VarEnum.VT_USERDEFINED => DescribeUserDefinedType(owner, descriptor.lpValue),
            _ => type.ToString()
        };

        if (isArray && type != VarEnum.VT_SAFEARRAY)
            description += "[]";
        if (isByRef)
            description += "&";
        return $"0x{rawType:X4}:{description}";
    }

    private static string DescribeUserDefinedType(ITypeInfo owner, nint referenceValue) {
        int referenceHandle = unchecked((int)referenceValue.ToInt64());
        owner.GetRefTypeInfo(referenceHandle, out ITypeInfo referencedType);
        try {
            return DescribeTypeIdentity(referencedType);
        }
        finally {
            Marshal.ReleaseComObject(referencedType);
        }
    }

    private static string DescribeTypeIdentity(ITypeInfo typeInfo) {
        typeInfo.GetTypeAttr(out nint attributePointer);
        if (attributePointer == nint.Zero)
            throw new InvalidOperationException("ITypeInfo::GetTypeAttr returned a null pointer.");

        try {
            TYPEATTR attributes = Marshal.PtrToStructure<TYPEATTR>(attributePointer);
            typeInfo.GetContainingTypeLib(out ITypeLib containingLibrary, out _);
            try {
                TYPELIBATTR libraryAttributes = ReadLibraryAttributes(containingLibrary);
                return $"{GetTypeName(typeInfo)}@{attributes.guid:D}:{attributes.typekind}:LIB={libraryAttributes.guid:D}";
            }
            finally {
                Marshal.ReleaseComObject(containingLibrary);
            }
        }
        finally {
            typeInfo.ReleaseTypeAttr(attributePointer);
        }
    }

    private static string ReadVariantConstant(nint variant) {
        ushort variantType = unchecked((ushort)Marshal.ReadInt16(variant));
        long value = variantType switch {
            2 => Marshal.ReadInt16(variant, 8),
            3 or 22 => Marshal.ReadInt32(variant, 8),
            16 => unchecked((sbyte)Marshal.ReadByte(variant, 8)),
            17 => Marshal.ReadByte(variant, 8),
            18 => unchecked((ushort)Marshal.ReadInt16(variant, 8)),
            19 or 23 => unchecked((uint)Marshal.ReadInt32(variant, 8)),
            20 => Marshal.ReadInt64(variant, 8),
            21 => unchecked((long)(ulong)Marshal.ReadInt64(variant, 8)),
            _ => throw new NotSupportedException($"Unsupported VARIANT constant type 0x{variantType:X4}.")
        };
        return $"0x{variantType:X4}:{value}";
    }

    private static string GetTypeName(ITypeInfo typeInfo) {
        typeInfo.GetDocumentation(-1, out string name, out _, out _, out _);
        return name ?? string.Empty;
    }

    private static List<string> CompareFingerprints(
        Dictionary<string, string> runtimeTypes,
        Dictionary<string, string> fileTypes) {

        var differences = new List<string>();
        foreach ((string key, string runtimeValue) in runtimeTypes) {
            if (!fileTypes.TryGetValue(key, out string? fileValue))
                differences.Add($"Type {GetFingerprintTypeName(runtimeValue)} ({key}) exists only at runtime.");
            else if (!runtimeValue.Equals(fileValue, StringComparison.Ordinal)) {
                (string runtimeLine, string fileLine) = FindFirstDifference(runtimeValue, fileValue);
                string addedMembers = DescribeRuntimeOnlyFunctions(runtimeValue, fileValue);
                differences.Add(
                    $"Type {GetFingerprintTypeName(runtimeValue)} ({key}) has different signatures. " +
                    $"Runtime: [{runtimeLine}] File: [{fileLine}]" + addedMembers);
            }
        }

        foreach (string key in fileTypes.Keys) {
            if (!runtimeTypes.ContainsKey(key))
                differences.Add($"Type {GetFingerprintTypeName(fileTypes[key])} ({key}) exists only in the TLB file.");
        }

        return differences;
    }

    private static string GetFingerprintTypeName(string fingerprint) {
        string firstLine = fingerprint.Split('\n', 2)[0];
        string[] fields = firstLine.Split('|');
        return fields.Length > 1 ? fields[1] : "<unnamed type>";
    }

    private static (string Runtime, string File) FindFirstDifference(string runtimeValue, string fileValue) {
        string[] runtimeLines = runtimeValue.Split('\n');
        string[] fileLines = fileValue.Split('\n');
        int count = Math.Max(runtimeLines.Length, fileLines.Length);

        for (int index = 0; index < count; index++) {
            string runtimeLine = index < runtimeLines.Length ? runtimeLines[index] : "<missing>";
            string fileLine = index < fileLines.Length ? fileLines[index] : "<missing>";
            if (!runtimeLine.Equals(fileLine, StringComparison.Ordinal))
                return (runtimeLine, fileLine);
        }

        return ("<missing>", "<missing>");
    }

    private static string DescribeRuntimeOnlyFunctions(string runtimeValue, string fileValue) {
        var fileFunctions = fileValue.Split('\n')
            .Where(line => line.StartsWith("FUNC|", StringComparison.Ordinal))
            .Select(RemoveFunctionIndex)
            .ToHashSet(StringComparer.Ordinal);

        string[] additions = runtimeValue.Split('\n')
            .Where(line => line.StartsWith("FUNC|", StringComparison.Ordinal))
            .Where(line => !fileFunctions.Contains(RemoveFunctionIndex(line)))
            .Select(DescribeFunction)
            .Distinct(StringComparer.Ordinal)
            .ToArray();

        return additions.Length == 0
            ? string.Empty
            : $" Runtime only: {string.Join(", ", additions)}.";
    }

    private static string RemoveFunctionIndex(string functionLine) {
        int firstSeparator = functionLine.IndexOf('|');
        int secondSeparator = functionLine.IndexOf('|', firstSeparator + 1);
        return secondSeparator < 0 ? functionLine : "FUNC" + functionLine[secondSeparator..];
    }

    private static string DescribeFunction(string functionLine) {
        string[] fields = functionLine.Split('|');
        return fields.Length > 11
            ? $"{fields[10]} [{fields[4]}, {fields[11]}]"
            : functionLine;
    }

    private static string ComputeHash(Dictionary<string, string> fingerprints) {
        var canonical = new StringBuilder();
        foreach ((string key, string value) in fingerprints.OrderBy(item => item.Key, StringComparer.OrdinalIgnoreCase))
            canonical.Append(key).Append('\n').Append(value).Append('\n');

        byte[] hash = SHA256.HashData(Encoding.UTF8.GetBytes(canonical.ToString()));
        return Convert.ToHexString(hash);
    }
}
