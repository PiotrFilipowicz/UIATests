using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using CiaAdapter.ComRuntime;

static unsafe class VariantTests {
    private static int _references;

    public static void Run() {
        // Minimal native IUnknown, so tests observe actual AddRef/Release balance.
        void** table = stackalloc void*[3];
        table[0] = (void*)(delegate* unmanaged[Stdcall]<IntPtr, Guid*, IntPtr*, int>)&QueryInterface;
        table[1] = (void*)(delegate* unmanaged[Stdcall]<IntPtr, uint>)&AddRef;
        table[2] = (void*)(delegate* unmanaged[Stdcall]<IntPtr, uint>)&Release;
        void** instance = stackalloc void*[1];
        instance[0] = table;
        var wrapper = new NativeReference((IntPtr)instance);
        _references = 1;
        Check(new object[] { "BSTR", wrapper });
        Check(new object[,] { { "BSTR", wrapper } });
        Check(new object[] { wrapper, new object() }, expectFailure: true);
        Check(new object[,] { { wrapper, new object() } }, expectFailure: true);
        Console.WriteLine("PASS: SAFEARRAY COM reference balance and partial construction cleanup.");
    }

    private static void Check(object value, bool expectFailure = false) {
        byte* variant = stackalloc byte[IntPtr.Size == 8 ? 24 : 16];
        ComStubOps.VariantInit((IntPtr)variant);
        bool failed = false;
        try {
            ComStubOps.ObjectToVariant(value, variant);
            if (_references != 2) throw new Exception("Temporary VARIANT leaked a COM reference.");
        } catch (NotSupportedException) { failed = true; }
        finally { ComStubOps.VariantClear((IntPtr)variant); }
        if (failed != expectFailure || _references != 1) {
            throw new Exception($"SAFEARRAY cleanup failed: references={_references}, failed={failed}.");
        }
    }

    private sealed class NativeReference(IntPtr pointer) : IComWrapper {
        public IntPtr ComPointer => pointer;
    }

    [UnmanagedCallersOnly(CallConvs = new[] { typeof(CallConvStdcall) })]
    private static int QueryInterface(IntPtr self, Guid* iid, IntPtr* result) {
        *result = self;
        _references++;
        return 0;
    }
    [UnmanagedCallersOnly(CallConvs = new[] { typeof(CallConvStdcall) })]
    private static uint AddRef(IntPtr self) => (uint)++_references;
    [UnmanagedCallersOnly(CallConvs = new[] { typeof(CallConvStdcall) })]
    private static uint Release(IntPtr self) => (uint)--_references;
}
