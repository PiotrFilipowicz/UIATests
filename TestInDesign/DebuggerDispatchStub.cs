#if NETFRAMEWORK
using System;
using System.Runtime.InteropServices;
using UiaAdapter.ComRuntime;

namespace Adapter.Adobe.InDesign;

internal sealed unsafe class DebuggerDispatchStub : IDisposable {
    private const int UndoModeId = 1129534797;
    private const int CellStylesId = 1348559731;
    private const int IndexId = 1885955192;
    private const int CountId = 1668183141;
    private const int FirstItemId = 1718186611;
    private const int LastItemId = 1818325876;
    private const int MiddleItemId = 1835623524;
    private const int AnyItemId = 1634629920;
    internal const int DynamicUndoModeId = 9001;
    private const int DynamicCellStylesId = 9002;
    internal const int DynamicItemId = 9003;
    private const int MemberNotFound = unchecked((int)0x80020003);
    internal const ushort DispatchMethodOrPropertyGet = 3;

    private struct State {
        public void** VTable;
        public int References;
        public int Lookups;
        public int LastInvokedId;
        public ushort LastInvokeFlags;
        public byte RejectStatic;
    }

#if NETFRAMEWORK
    [UnmanagedFunctionPointer(CallingConvention.StdCall)]
    private delegate int GetTypeInfoCountCallback(State* state, uint* count);

    private static readonly ComStubOps.QueryInterfaceDelegate QueryInterfaceDelegate = (state, iid, result) => QueryInterface((State*)state, iid, result);
    private static readonly ComStubOps.AddRefDelegate AddRefDelegate = state => AddRef((State*)state);
    private static readonly ComStubOps.ReleaseDelegate ReleaseDelegate = state => Release((State*)state);
    private static readonly GetTypeInfoCountCallback GetTypeInfoCountDelegate = GetTypeInfoCount;
    private static readonly ComInvoker.GetTypeInfoDelegate GetTypeInfoDelegate = (state, index, lcid, result) => GetTypeInfo((State*)state, index, lcid, result);
    private static readonly ComInvoker.GetIDsOfNamesDelegate GetIdsOfNamesDelegate = (state, iid, names, count, lcid, result) => GetIdsOfNames((State*)state, iid, (char**)names, count, lcid, result);
    private static readonly ComInvoker.InvokeDelegate InvokeDelegate = (state, id, iid, lcid, flags, parameters, result, exception, argumentError) => Invoke((State*)state, id, iid, lcid, flags, parameters, (byte*)result, exception, argumentError);
#endif

    private State* _state;
    public IntPtr Pointer => (IntPtr)_state;
    public int ReferenceCount => _state->References;
    public int LookupCount => _state->Lookups;
    public bool RejectStatic { set => _state->RejectStatic = value ? (byte)1 : (byte)0; }
    public int LastInvokedId => _state->LastInvokedId;
    public ushort LastInvokeFlags => _state->LastInvokeFlags;

    public DebuggerDispatchStub() {
#if NETFRAMEWORK
        _state = (State*)Marshal.AllocHGlobal(sizeof(State));
        *_state = default;
        try {
            _state->VTable = (void**)Marshal.AllocHGlobal(7 * sizeof(void*));
            _state->References = 1;
            _state->VTable[0] = (void*)Marshal.GetFunctionPointerForDelegate(QueryInterfaceDelegate);
            _state->VTable[1] = (void*)Marshal.GetFunctionPointerForDelegate(AddRefDelegate);
            _state->VTable[2] = (void*)Marshal.GetFunctionPointerForDelegate(ReleaseDelegate);
            _state->VTable[3] = (void*)Marshal.GetFunctionPointerForDelegate(GetTypeInfoCountDelegate);
            _state->VTable[4] = (void*)Marshal.GetFunctionPointerForDelegate(GetTypeInfoDelegate);
            _state->VTable[5] = (void*)Marshal.GetFunctionPointerForDelegate(GetIdsOfNamesDelegate);
            _state->VTable[6] = (void*)Marshal.GetFunctionPointerForDelegate(InvokeDelegate);
        }
        catch {
            Marshal.FreeHGlobal((IntPtr)_state->VTable);
            Marshal.FreeHGlobal((IntPtr)_state);
            _state = null;
            throw;
        }
#else
        _state = (State*)NativeMemory.AllocZeroed((nuint)sizeof(State));
        _state->VTable = (void**)NativeMemory.AllocZeroed(7, (nuint)sizeof(void*));
        _state->References = 1;
        _state->VTable[0] = (void*)(delegate* unmanaged[Stdcall]<State*, Guid*, IntPtr*, int>)&QueryInterface;
        _state->VTable[1] = (void*)(delegate* unmanaged[Stdcall]<State*, uint>)&AddRef;
        _state->VTable[2] = (void*)(delegate* unmanaged[Stdcall]<State*, uint>)&Release;
        _state->VTable[3] = (void*)(delegate* unmanaged[Stdcall]<State*, uint*, int>)&GetTypeInfoCount;
        _state->VTable[4] = (void*)(delegate* unmanaged[Stdcall]<State*, uint, uint, IntPtr*, int>)&GetTypeInfo;
        _state->VTable[5] = (void*)(delegate* unmanaged[Stdcall]<State*, Guid*, char**, uint, uint, int*, int>)&GetIdsOfNames;
        _state->VTable[6] = (void*)(delegate* unmanaged[Stdcall]<State*, int, Guid*, uint, ushort, void*, byte*, void*, uint*, int>)&Invoke;
#endif
    }

    public void Dispose() {
        if (_state == null)
            return;
#if NETFRAMEWORK
        Marshal.FreeHGlobal((IntPtr)_state->VTable);
        Marshal.FreeHGlobal((IntPtr)_state);
#else
        NativeMemory.Free(_state->VTable);
        NativeMemory.Free(_state);
#endif
        _state = null;
    }

#if !NETFRAMEWORK
    [UnmanagedCallersOnly(CallConvs = new[] { typeof(CallConvStdcall) })]
#endif
    private static int QueryInterface(State* state, Guid* iid, IntPtr* result) {
        *result = IntPtr.Zero;
        if (*iid != ComStubOps.IID_IUnknown && *iid != ComStubOps.IID_IDispatch)
            return unchecked((int)0x80004002);
        *result = (IntPtr)state;
        state->References++;
        return 0;
    }

#if !NETFRAMEWORK
    [UnmanagedCallersOnly(CallConvs = new[] { typeof(CallConvStdcall) })]
#endif
    private static uint AddRef(State* state) => (uint)++state->References;

#if !NETFRAMEWORK
    [UnmanagedCallersOnly(CallConvs = new[] { typeof(CallConvStdcall) })]
#endif
    private static uint Release(State* state) => (uint)--state->References;

#if !NETFRAMEWORK
    [UnmanagedCallersOnly(CallConvs = new[] { typeof(CallConvStdcall) })]
#endif
    private static int GetTypeInfoCount(State* state, uint* count) {
        *count = 0;
        return 0;
    }

#if !NETFRAMEWORK
    [UnmanagedCallersOnly(CallConvs = new[] { typeof(CallConvStdcall) })]
#endif
    private static int GetTypeInfo(State* state, uint index, uint lcid, IntPtr* result) {
        *result = IntPtr.Zero;
        return unchecked((int)0x80004001);
    }

#if !NETFRAMEWORK
    [UnmanagedCallersOnly(CallConvs = new[] { typeof(CallConvStdcall) })]
#endif
    private static int GetIdsOfNames(State* state, Guid* iid, char** names, uint count, uint lcid, int* result) {
        state->Lookups++;
        *result = Marshal.PtrToStringUni((IntPtr)names[0]) switch {
            "ActiveScriptUndoMode" => DynamicUndoModeId,
            "AllCellStyles" => DynamicCellStylesId,
            "Item" => DynamicItemId,
            _ => -1
        };
        return *result == -1 ? unchecked((int)0x80020006) : 0;
    }

#if !NETFRAMEWORK
    [UnmanagedCallersOnly(CallConvs = new[] { typeof(CallConvStdcall) })]
#endif
    private static int Invoke(State* state, int id, Guid* iid, uint lcid, ushort flags, void* parameters, byte* result, void* exception, uint* argumentError) {
        state->LastInvokedId = id;
        state->LastInvokeFlags = flags;
        if (state->RejectStatic != 0 && id == UndoModeId)
            return MemberNotFound;
        if (id is CellStylesId or DynamicCellStylesId) {
            *(ushort*)result = 9; // VT_DISPATCH owns one reference to the returned collection.
            *(IntPtr*)(result + 8) = (IntPtr)state;
            state->References++;
            return 0;
        }
        if (id is FirstItemId or LastItemId or MiddleItemId or AnyItemId) {
            if (flags != DispatchMethodOrPropertyGet)
                return MemberNotFound;
            *(ushort*)result = 9;
            *(IntPtr*)(result + 8) = (IntPtr)state;
            state->References++;
            return 0;
        }
        int value;
        switch (id) {
            case UndoModeId:
            case DynamicUndoModeId:
                value = (int)idUndoModes.idScriptRequest;
                break;
            case CountId:
                value = 1;
                break;
            case IndexId:
                value = -42;
                break;
            case 0:
            case DynamicItemId:
                value = 42;
                break;
            default:
                return MemberNotFound;
        }
        *(ushort*)result = 3; // VT_I4
        *(int*)(result + 8) = value;
        return 0;
    }
}
#endif