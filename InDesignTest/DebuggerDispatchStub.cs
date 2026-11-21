using System;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using AdobeAdapter;
using UiaAdapter.ComRuntime;

namespace InDesign;

internal sealed unsafe class DebuggerDispatchStub : IDisposable {
    private const int UndoModeId = 1129534797;
    private const int CellStylesId = 1348559731;
    private const int IndexId = 1885955192;
    private const int DynamicUndoModeId = 9001;
    private const int DynamicCellStylesId = 9002;
    internal const int DynamicItemId = 9003;
    private const int MemberNotFound = unchecked((int)0x80020003);

    private struct State {
        public void** VTable;
        public int References;
        public int Lookups;
        public int LastInvokedId;
        public bool RejectStatic;
    }

    private State* _state;
    public IntPtr Pointer => (IntPtr)_state;
    public int ReferenceCount => _state->References;
    public int LookupCount => _state->Lookups;
    public bool RejectStatic { set => _state->RejectStatic = value; }
    public int LastInvokedId => _state->LastInvokedId;

    public DebuggerDispatchStub() {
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
    }

    public void Dispose() {
        if (_state == null)
            return;
        NativeMemory.Free(_state->VTable);
        NativeMemory.Free(_state);
        _state = null;
    }

    [UnmanagedCallersOnly(CallConvs = new[] { typeof(CallConvStdcall) })]
    private static int QueryInterface(State* state, Guid* iid, IntPtr* result) {
        *result = IntPtr.Zero;
        if (*iid != ComStubOps.IID_IUnknown && *iid != ComStubOps.IID_IDispatch)
            return unchecked((int)0x80004002);
        *result = (IntPtr)state;
        state->References++;
        return 0;
    }

    [UnmanagedCallersOnly(CallConvs = new[] { typeof(CallConvStdcall) })]
    private static uint AddRef(State* state) => (uint)++state->References;

    [UnmanagedCallersOnly(CallConvs = new[] { typeof(CallConvStdcall) })]
    private static uint Release(State* state) => (uint)--state->References;

    [UnmanagedCallersOnly(CallConvs = new[] { typeof(CallConvStdcall) })]
    private static int GetTypeInfoCount(State* state, uint* count) {
        *count = 0;
        return 0;
    }

    [UnmanagedCallersOnly(CallConvs = new[] { typeof(CallConvStdcall) })]
    private static int GetTypeInfo(State* state, uint index, uint lcid, IntPtr* result) {
        *result = IntPtr.Zero;
        return unchecked((int)0x80004001);
    }

    [UnmanagedCallersOnly(CallConvs = new[] { typeof(CallConvStdcall) })]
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

    [UnmanagedCallersOnly(CallConvs = new[] { typeof(CallConvStdcall) })]
    private static int Invoke(State* state, int id, Guid* iid, uint lcid, ushort flags, void* parameters, byte* result, void* exception, uint* argumentError) {
        state->LastInvokedId = id;
        if (state->RejectStatic && id == UndoModeId)
            return MemberNotFound;
        if (id is CellStylesId or DynamicCellStylesId) {
            *(ushort*)result = 9; // VT_DISPATCH owns one reference to the returned collection.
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
