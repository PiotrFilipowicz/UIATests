using Adapter.Office;
using System;
using UiaAdapter.ComRuntime;
namespace TestVariant {
    internal class VariantTest {
        static void Main(string[] args) {
            //ValidateEmptyObjectContract();
            ValidateNativeVariantContract();
        }
        //private static void ValidateEmptyObjectContract() {
        //    try {
        //        object emptyResult = ComStubOps.VariantToObject<ComProxy>(emptyVariant);
        //        if (emptyResult is not ComProxy empty || !empty.IsMissing || empty != null) {
        //            throw new InvalidOperationException("VT_EMPTY did not map to an empty ComProxy.");
        //        }
        //    }
        //    finally {
        //        ComStubOps.VariantClear((IntPtr)emptyVariant);
        //    }
        //}

        private static unsafe void ValidateNativeVariantContract() {
            AssertVariantRoundTrip("BSTR", "A\0B — ąęść");
            AssertVariantRoundTrip("Int16", (short)-12345);
            AssertVariantRoundTrip("UInt16", (ushort)54321);
            AssertVariantRoundTrip("Int32", -123456789);
            AssertVariantRoundTrip("UInt32", 4_000_000_000u);
            AssertVariantRoundTrip("Int64", -5_000_000_000L);
            AssertVariantRoundTrip("UInt64", 10_000_000_000UL);
            AssertVariantRoundTrip("SByte", (sbyte)-100);
            AssertVariantRoundTrip("Byte", (byte)250);
            AssertVariantRoundTrip("Boolean", true);
            AssertVariantRoundTrip("Single", 123.25f);
            AssertVariantRoundTrip("Double", 12345.6789d);
            AssertVariantRoundTrip("Decimal", 98765.4321m);
            AssertVariantRoundTrip("DateTime", new DateTime(2026, 11, 6, 12, 34, 56, DateTimeKind.Unspecified));

            int emptyVariantSize = IntPtr.Size == 8 ? 24 : 16;
            byte* emptyVariant = stackalloc byte[emptyVariantSize];
            ComStubOps.VariantInit((IntPtr)emptyVariant);

            object stringResult = RoundTripVariant(new[] { "Step_Node_0", "Zażółć", "A\0B", string.Empty });
            if (stringResult is not string[] strings ||
                !strings.SequenceEqual(new[] { "Step_Node_0", "Zażółć", "A\0B", string.Empty })) {
                throw new InvalidOperationException("The SAFEARRAY(VT_BSTR) round trip failed.");
            }

            object intResult = RoundTripVariant(new[] { int.MinValue, -1, 0, int.MaxValue });
            if (intResult is not int[] integers ||
                !integers.SequenceEqual(new[] { int.MinValue, -1, 0, int.MaxValue })) {
                throw new InvalidOperationException("The SAFEARRAY(VT_I4) round trip failed.");
            }

            object mixedResult = RoundTripVariant(new object[] { "Alpha", 42, true, 12.5d });
            if (mixedResult is not object[] mixed || mixed.Length != 4 ||
                Convert.ToString(mixed[0]) != "Alpha" || Convert.ToInt32(mixed[1]) != 42 ||
                !Convert.ToBoolean(mixed[2]) || Math.Abs(Convert.ToDouble(mixed[3]) - 12.5d) > 0.0001d) {
                throw new InvalidOperationException("The SAFEARRAY(VT_VARIANT) round trip failed.");
            }

            object[,] matrix = {
            { "A1", 10 },
            { "A2", 20.5d }
        };
            object matrixResult = RoundTripVariant(matrix);
            if (matrixResult is not object[,] output || output.GetLength(0) != 2 || output.GetLength(1) != 2 ||
                Convert.ToString(output[0, 0]) != "A1" || Convert.ToInt32(output[0, 1]) != 10 ||
                Convert.ToString(output[1, 0]) != "A2" || Math.Abs(Convert.ToDouble(output[1, 1]) - 20.5d) > 0.0001d) {
                throw new InvalidOperationException("The two-dimensional SAFEARRAY(VT_VARIANT) round trip failed.");
            }
        }

        private static unsafe object RoundTripVariant(object value) {
            int variantSize = IntPtr.Size == 8 ? 24 : 16;
            byte* variant = stackalloc byte[variantSize];
            ComStubOps.VariantInit((IntPtr)variant);
            try {
                ComStubOps.ObjectToVariant(value, variant);
                return ComStubOps.VariantToObject<ComProxy>(variant);
            }
            finally {
                ComStubOps.VariantClear((IntPtr)variant);
            }
        }

        private static void AssertVariantRoundTrip<T>(string name, T expected) where T : IEquatable<T> {
            object actual = RoundTripVariant(expected!);
            if (actual is not T typed || !expected.Equals(typed)) {
                throw new InvalidOperationException($"VARIANT round trip failed for {name}. Expected '{expected}', got '{actual}'.");
            }
        }

    }
}
