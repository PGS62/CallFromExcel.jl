using System;
using System.Collections.Generic;
using CallFromExcel.AddIn;

namespace CallFromExcel.AddIn.TestHarness
{
    // Self-contained correctness suite for WireFormat - no Excel, VBA or Julia needed: round trips
    // of every type, the layout of a message, the rules for decoding for a worksheet or for VBA,
    // and malformed messages, which must be refused rather than misread.
    internal static class WireFormatTests
    {
        private static int _pass;
        private static int _fail;

        private static readonly WireFormat.DecodeOptions Vba = new WireFormat.DecodeOptions();
        private static readonly WireFormat.DecodeOptions Worksheet = new WireFormat.DecodeOptions
        {
            AllowNesting = false, StringLengthLimit = 32768, VectorToColumn = true, ForWorksheet = true,
        };

        public static bool RunAll()
        {
            _pass = 0;
            _fail = 0;

            TestLayout();

            RoundTrip("Double", 3.14159);
            RoundTrip("Double negative", -2.5);
            RoundTrip("Double zero", 0.0);
            RoundTrip("Double NaN", double.NaN);
            RoundTrip("String", "Hello, world!");
            RoundTrip("String empty", "");
            RoundTrip("String non-ASCII", "h\u00e9llo \u00a3 \U0001F600");
            RoundTrip("Boolean true", true);
            RoundTrip("Boolean false", false);
            RoundTrip("Int16", (short)-12345);
            RoundTrip("Int32", 123456789);
            RoundTrip("Int32 negative", -42);
            RoundTrip("Byte", (byte)200);
            RoundTrip("Single", 1.5f);
            RoundTrip("Single negative", -0.25f);
            RoundTrip("Int64", long.MaxValue);
            RoundTrip("Int64 negative", long.MinValue);
            RoundTrip("Empty (null)", null);
            RoundTrip("Null (DBNull)", DBNull.Value);
            RoundTrip("Date only", new DateTime(2025, 12, 22));
            RoundTrip("DateTime with time", new DateTime(2025, 12, 22, 14, 30, 45));
            RoundTrip("DateTime before 1899-12-30", new DateTime(1899, 12, 29, 6, 0, 0));
            TestDates();
            TestErrors();

            RoundTripArray("1-D Double array", new object[] { 1.0, 2.0, 3.0, 4.0, 5.0 });
            RoundTripArray("1-D String array", new object[] { "a", "bb", "ccc" });
            RoundTripArray("1-D mixed array", new object[] { 1.0, "two", true, (short)4, null, DBNull.Value, 7L });
            Test2DArray();
            Test3DArray();
            TestNx1Collapse();
            TestVbaArrays();
            TestLargeArrays();
            TestDictionary();
            TestNesting();
            TestHandles();
            TestCall();
            TestWorksheetRules();
            TestIntRange();
            TestFailure();
            TestMalformed();

            Console.WriteLine();
            Console.WriteLine(_pass + " passed, " + _fail + " failed.");
            return _fail == 0;
        }

        // The header and sections of a small message, byte for byte.
        private static void TestLayout()
        {
            byte[] b = WireFormat.Encode(new object[] { 1.0, "ab" });
            CheckTrue("magic", b[0] == 'X' && b[1] == 'L' && b[2] == 'B' && b[3] == '2');
            CheckTrue("rank 1", BitConverter.ToInt32(b, 4) == 1);
            CheckTrue("nchars 2", BitConverter.ToInt64(b, 8) == 2);
            CheckTrue("nblob 0", BitConverter.ToInt64(b, 16) == 0);
            CheckTrue("dims", BitConverter.ToInt64(b, 24) == 2);
            CheckTrue("tags", b[32] == WireFormat.TagDouble && b[33] == WireFormat.TagString && b[34] == 0 && b[39] == 0);
            CheckTrue("slot of a Double", BitConverter.ToDouble(b, 40) == 1.0);
            CheckTrue("slot of a String", BitConverter.ToInt64(b, 48) == (0L | (2L << 32)));
            CheckTrue("chars, UTF-16", b[56] == 'a' && b[57] == 0 && b[58] == 'b' && b[59] == 0);
            CheckTrue("padded to a multiple of 8", b.Length == 64 && b[60] == 0 && b[63] == 0);

            byte[] s = WireFormat.Encode(2.5);
            CheckTrue("a single value is rank 0", BitConverter.ToInt32(s, 4) == 0 && s.Length == 40 && s[24] == WireFormat.TagDouble);
        }

        // Date serials count straight through, as Julia computes them: 1899-12-29 06:00 is -0.75
        // days (not -1.25 as OLE Automation dates have it).
        private static void TestDates()
        {
            byte[] early = WireFormat.Encode(new DateTime(1899, 12, 29, 6, 0, 0));
            CheckTrue("DateTime before 1899-12-30 is Julia's serial", early[24] == WireFormat.TagDateTime && BitConverter.ToDouble(early, 32) == -0.75);
            byte[] date = WireFormat.Encode(new DateTime(1898, 12, 30));
            CheckTrue("a whole day is a Date", date[24] == WireFormat.TagDate && BitConverter.ToInt64(date, 32) == -365);
        }

        private static void TestErrors()
        {
            object e = WireFormat.Decode(WireFormat.Encode(new ExcelErrorValue(2007)), Vba);
            CheckTrue("Error round-trip", e is ExcelErrorValue && ((ExcelErrorValue)e).Code == 2007);
            // VBA's CVErr arrives over COM as an Int32 0x800A0000 | code.
            object cverr = WireFormat.Decode(WireFormat.Encode(unchecked((int)0x800A07FA)), Vba);
            CheckTrue("CVErr as Int32 is an error", cverr is ExcelErrorValue && ((ExcelErrorValue)cverr).Code == 2042);
            var mapped = WireFormat.Decode(WireFormat.Encode(new ExcelErrorValue(2042)), new WireFormat.DecodeOptions { MapError = c => "mapped " + c });
            Check("MapError", mapped, "mapped 2042");
        }

        private static void Test2DArray()
        {
            var arr = new object[2, 3];
            arr[0, 0] = 1.0; arr[1, 0] = 2.0;
            arr[0, 1] = "x"; arr[1, 1] = "y";
            arr[0, 2] = true; arr[1, 2] = false;
            var decoded = WireFormat.Decode(WireFormat.Encode(arr), Vba) as object[,];
            CheckTrue("2-D array round-trip", decoded != null && decoded.GetLength(0) == 2 && decoded.GetLength(1) == 3 &&
                Equals(decoded[0, 0], 1.0) && Equals(decoded[1, 2], false) && Equals(decoded[0, 1], "x"));

            var doubles = new object[2, 2] { { 1.0, 3.0 }, { 2.0, 4.0 } };
            var d = WireFormat.Decode(WireFormat.Encode(doubles), Vba) as double[,];
            CheckTrue("all-Double 2-D array decodes to double[,]", d != null && d[0, 0] == 1 && d[1, 0] == 2 && d[0, 1] == 3 && d[1, 1] == 4);
        }

        private static void Test3DArray()
        {
            var arr = Array.CreateInstance(typeof(object), 2, 2, 2);
            int v = 0;
            for (int k = 0; k < 2; k++)
                for (int j = 0; j < 2; j++)
                    for (int i = 0; i < 2; i++)
                        arr.SetValue((double)(v++), i, j, k);
            var decoded = WireFormat.Decode(WireFormat.Encode(arr), Vba) as double[,,];
            bool ok = decoded != null;
            v = 0;
            for (int k = 0; k < 2 && ok; k++)
                for (int j = 0; j < 2; j++)
                    for (int i = 0; i < 2; i++)
                        if (decoded[i, j, k] != v++) ok = false;
            CheckTrue("3-D all-Double array round-trip", ok);

            var ten = Array.CreateInstance(typeof(object), new[] { 2, 1, 1, 1, 1, 1, 1, 1, 1, 2 });
            ten.SetValue("a", 0, 0, 0, 0, 0, 0, 0, 0, 0, 0); ten.SetValue(4.0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 1);
            var tenBack = WireFormat.Decode(WireFormat.Encode(ten), Vba) as Array;
            CheckTrue("10-D array round-trip", tenBack != null && tenBack.Rank == 10 && Equals(tenBack.GetValue(0, 0, 0, 0, 0, 0, 0, 0, 0, 0), "a") && Equals(tenBack.GetValue(1, 0, 0, 0, 0, 0, 0, 0, 0, 1), 4.0));

            arr.SetValue("mixed", 0, 0, 0);
            var mixed = WireFormat.Decode(WireFormat.Encode(arr), Vba) as Array;
            CheckTrue("3-D mixed array round-trip", mixed != null && mixed.Rank == 3 && Equals(mixed.GetValue(0, 0, 0), "mixed") && Equals(mixed.GetValue(1, 1, 1), 7.0));
        }

        // An n x 1 array is sent as a vector, as a single-column range arrives in Julia.
        private static void TestNx1Collapse()
        {
            var arr = new object[3, 1];
            arr[0, 0] = "a"; arr[1, 0] = "b"; arr[2, 0] = "c";
            byte[] b = WireFormat.Encode(arr);
            CheckTrue("n x 1 is sent as rank 1", BitConverter.ToInt32(b, 4) == 1 && BitConverter.ToInt64(b, 24) == 3);
            var column = WireFormat.Decode(b, Worksheet) as object[,];
            CheckTrue("a vector decodes to a column for a worksheet", column != null && column.GetLength(0) == 3 && column.GetLength(1) == 1 && Equals(column[2, 0], "c"));
            var vector = WireFormat.Decode(b, Vba) as object[];
            CheckTrue("a vector decodes to a vector for VBA", vector != null && vector.Length == 3);
        }

        // VBA arrays arrive over COM with lower bounds other than 0, and typed.
        private static void TestVbaArrays()
        {
            var oneBased = Array.CreateInstance(typeof(object), new[] { 2, 2 }, new[] { 1, 1 });
            oneBased.SetValue("a", 1, 1); oneBased.SetValue("b", 2, 1); oneBased.SetValue("c", 1, 2); oneBased.SetValue(4.0, 2, 2);
            var m = WireFormat.Decode(WireFormat.Encode(oneBased), Vba) as object[,];
            CheckTrue("1-based 2-D VBA array", m != null && Equals(m[0, 0], "a") && Equals(m[1, 0], "b") && Equals(m[0, 1], "c") && Equals(m[1, 1], 4.0));

            var typed = Array.CreateInstance(typeof(double), new[] { 3 }, new[] { 1 });
            typed.SetValue(1.5, 1); typed.SetValue(2.5, 2); typed.SetValue(3.5, 3);
            var t = WireFormat.Decode(WireFormat.Encode(typed), Vba) as double[];
            CheckTrue("1-based typed Double() VBA array", t != null && t.Length == 3 && t[0] == 1.5 && t[2] == 3.5);

            var strings = WireFormat.Decode(WireFormat.Encode(new[] { "x", "y" }), Vba) as object[];
            CheckTrue("typed String() array", strings != null && Equals(strings[1], "y"));
        }

        // Big enough to be encoded and decoded in parallel chunks.
        private static void TestLargeArrays()
        {
            const int rows = 120000, cols = 3;
            var rnd = new Random(42);
            var arr = new object[rows, cols];
            for (int j = 0; j < cols; j++)
                for (int i = 0; i < rows; i++)
                    arr[i, j] = j == 0 ? (object)("w" + i + (i % 7 == 0 ? "\u00e9" : "")) : j == 1 ? (object)rnd.NextDouble() : (i % 3 == 0 ? null : (object)(i % 2 == 0));
            var decoded = WireFormat.Decode(WireFormat.Encode(arr), Vba) as object[,];
            bool ok = decoded != null && decoded.GetLength(0) == rows && decoded.GetLength(1) == cols;
            for (int j = 0; j < cols && ok; j++)
                for (int i = 0; i < rows; i++)
                    if (!Equals(decoded[i, j], arr[i, j])) { ok = false; break; }
            CheckTrue("large mixed array round-trip (parallel)", ok);

            var doubles = new object[rows, 2];
            for (int i = 0; i < rows; i++) { doubles[i, 0] = (double)i; doubles[i, 1] = -i * 0.5; }
            var d = WireFormat.Decode(WireFormat.Encode(doubles), Worksheet) as double[,];
            CheckTrue("large Double array round-trip (parallel)", d != null && d[rows - 1, 0] == rows - 1 && d[rows - 1, 1] == -(rows - 1) * 0.5);
        }

        private static void TestDictionary()
        {
            var dict = new JuliaDictionary();
            dict.Add("name", "Julia");
            dict.Add("version", 1.13);
            dict.Add((short)42, true);
            var decoded = WireFormat.Decode(WireFormat.Encode(dict), Vba) as JuliaDictionary;
            var entries = decoded == null ? null : new List<KeyValuePair<object, object>>(decoded.Entries);
            CheckTrue("Dictionary round-trip", entries != null && entries.Count == 3 && Equals(entries[0].Value, "Julia") &&
                Equals(entries[1].Value, 1.13) && Equals(entries[2].Key, (short)42) && Equals(entries[2].Value, true));

            var numbers = new JuliaDictionary();
            numbers.Add(1.0, 2.0);
            var n = WireFormat.Decode(WireFormat.Encode(numbers), Vba) as JuliaDictionary;
            CheckTrue("Dictionary of Doubles", n != null && n.Count == 1);

            var empty = WireFormat.Decode(WireFormat.Encode(new JuliaDictionary()), Vba) as JuliaDictionary;
            CheckTrue("empty Dictionary", empty != null && empty.Count == 0);

            bool refused = false;
            try { WireFormat.Decode(WireFormat.Encode(dict), Worksheet); }
            catch (InvalidOperationException ex) { refused = ex.Message == "Excel cannot display variables of type Dictionary"; }
            CheckTrue("Dictionary refused for a worksheet", refused);
        }

        // Arrays in arrays: for VBA only.
        private static void TestNesting()
        {
            var nested = new object[] { new object[] { 1.0, "x" }, new[] { 2.0, 3.0 }, "y" };
            var decoded = WireFormat.Decode(WireFormat.Encode(nested), Vba) as object[];
            CheckTrue("nested arrays round-trip", decoded != null && decoded.Length == 3 && decoded[0] is object[] && decoded[1] is double[] &&
                Equals(((object[])decoded[0])[1], "x") && ((double[])decoded[1])[1] == 3.0 && Equals(decoded[2], "y"));

            bool refused = false;
            try { WireFormat.Decode(WireFormat.Encode(nested), Worksheet); }
            catch (InvalidOperationException ex) { refused = ex.Message == "Excel cannot display arrays containing arrays"; }
            CheckTrue("nested arrays refused for a worksheet", refused);

            var deep = new object[] { new object[] { new object[] { new object[] { "deep" } } } };
            object x = WireFormat.Decode(WireFormat.Encode(deep), Vba);
            for (int i = 0; i < 4 && x is object[]; i++) x = ((object[])x)[0];
            Check("four levels deep", x, "deep");
        }

        private static void TestHandles()
        {
            byte[] b = WireFormat.Encode(new JuliaHandleRef("7@abc"));
            CheckTrue("a handle is a Handle with its key as a string", b[24] == WireFormat.TagHandle && BitConverter.ToInt64(b, 8) == 5);
            byte[] arr = WireFormat.Encode(new object[] { "jl:x#7@abc" }, v => v is string && ((string)v).StartsWith("jl:") ? new JuliaHandleRef(((string)v).Substring(4)) : v);
            CheckTrue("a map turns an element into a Handle", arr[32] == WireFormat.TagHandle);
        }

        // A call: the function name and arguments as a rank-1 array, array arguments sent after it.
        private static void TestCall()
        {
            var range = new object[2, 2] { { 1.0, "a" }, { 2.0, "b" } };
            byte[][] pieces = WireFormat.EncodeCall("identity", new object[] { range, 5.0 }, null);
            CheckTrue("a call is the call's message, then each array argument's", pieces.Length == 2);
            int total = pieces[0].Length + pieces[1].Length;
            var joined = new byte[total];
            Buffer.BlockCopy(pieces[0], 0, joined, 0, pieces[0].Length);
            Buffer.BlockCopy(pieces[1], 0, joined, pieces[0].Length, pieces[1].Length);
            var call = WireFormat.Decode(joined, Vba) as object[];
            CheckTrue("a call decodes as one message", call != null && call.Length == 3 && Equals(call[0], "identity") && Equals(call[2], 5.0) &&
                call[1] is object[,] && Equals(((object[,])call[1])[1, 1], "b"));
        }

        // For a worksheet: integers are Doubles, Empty and errors as the caller says.
        private static void TestWorksheetRules()
        {
            var sheet = new WireFormat.DecodeOptions { AllowNesting = false, VectorToColumn = true, ForWorksheet = true, Empty = "EMPTY", MapError = c => "ERR" + c };
            Check("Int64 is a Double on a worksheet", WireFormat.Decode(WireFormat.Encode(7L), sheet), 7.0);
            var longs = WireFormat.Decode(WireFormat.Encode(new object[] { 1L, 2L }), sheet) as double[,];
            CheckTrue("all-Int64 array is a double column on a worksheet", longs != null && longs[1, 0] == 2.0);
            var forVba = WireFormat.Decode(WireFormat.Encode(new object[] { 1L, 2L }), Vba) as object[];
            CheckTrue("all-Int64 array is boxed Int64 for VBA", forVba != null && Equals(forVba[1], 2L));
            var mixed = WireFormat.Decode(WireFormat.Encode(new object[] { null, new ExcelErrorValue(2042) }), sheet) as object[,];
            CheckTrue("Empty and errors as the caller says", mixed != null && Equals(mixed[0, 0], "EMPTY") && Equals(mixed[1, 0], "ERR2042"));

            bool refused = false;
            try { WireFormat.Decode(WireFormat.Encode(new object[0]), Worksheet); }
            catch (InvalidOperationException ex) { refused = ex.Message == "Excel cannot display arrays with zero elements"; }
            CheckTrue("empty array refused for a worksheet", refused);
            CheckTrue("empty array for VBA", WireFormat.Decode(WireFormat.Encode(new object[0]), Vba) is object[]);

            bool tooLong = false;
            try { WireFormat.Decode(WireFormat.Encode(new string('x', 32768)), Worksheet); }
            catch (InvalidOperationException ex) { tooLong = ex.Message.StartsWith("Data contains a string of length 32,768"); }
            CheckTrue("a string over 32,767 refused for a worksheet", tooLong);
            Check("a string of 32,767 is fine", ((string)WireFormat.Decode(WireFormat.Encode(new string('x', 32767)), Worksheet)).Length, 32767);
            bool elementTooLong = false;
            try { WireFormat.Decode(WireFormat.Encode(new object[] { new string('x', 32768) }), Worksheet); }
            catch (InvalidOperationException) { elementTooLong = true; }
            CheckTrue("an element over 32,767 refused for a worksheet", elementTooLong);
        }

        // An integer range (Julia -> Excel only), built by hand: rank 0, IntRange, three Int64s.
        private static void TestIntRange()
        {
            byte[] r = RangeMessage(5, 10, 2);   // 10, 12, 14, 16, 18
            var forVba = WireFormat.Decode(r, Vba) as object[];
            CheckTrue("range for VBA is boxed Int64", forVba != null && forVba.Length == 5 && Equals(forVba[0], 10L) && Equals(forVba[4], 18L));
            var sheet = WireFormat.Decode(r, Worksheet) as double[,];
            CheckTrue("range for a worksheet is a double column", sheet != null && sheet.GetLength(0) == 5 && sheet[4, 0] == 18);
            // Beyond 2^53 a Double can't hold every integer: elements are computed in Int64.
            var big = WireFormat.Decode(RangeMessage(3, 1152921504606846977L, 1), Vba) as object[];
            CheckTrue("range beyond 2^53 is exact", big != null && Equals(big[2], 1152921504606846979L));
        }

        private static byte[] RangeMessage(long n, long first, long step)
        {
            var b = new byte[64];
            b[0] = (byte)'X'; b[1] = (byte)'L'; b[2] = (byte)'B'; b[3] = (byte)'2';
            Buffer.BlockCopy(BitConverter.GetBytes(24L), 0, b, 16, 8);         // nblob
            b[24] = WireFormat.TagIntRange;
            Buffer.BlockCopy(BitConverter.GetBytes(24L << 32), 0, b, 32, 8);   // offset 0, length 24
            Buffer.BlockCopy(BitConverter.GetBytes(n), 0, b, 40, 8);
            Buffer.BlockCopy(BitConverter.GetBytes(first), 0, b, 48, 8);
            Buffer.BlockCopy(BitConverter.GetBytes(step), 0, b, 56, 8);
            return b;
        }

        // A failure (Julia -> Excel only) is the message of a string, retagged.
        private static void TestFailure()
        {
            byte[] f = WireFormat.Encode("MethodError: oops");
            f[24] = WireFormat.TagFailure;
            string message = null;
            try { WireFormat.Decode(f); }
            catch (JuliaException ex) { message = ex.Message; }
            Check("a Failure raises JuliaException with its message", message, "MethodError: oops");
            Check("FailureMessage", WireFormat.FailureMessage(f), "MethodError: oops");
            Check("FailureMessage of a string", WireFormat.FailureMessage(WireFormat.Encode("#Looks like an error!")), null);
            byte[] inArray = WireFormat.Encode(new object[] { "x" });
            inArray[32] = WireFormat.TagFailure;
            bool refused = false;
            try { WireFormat.Decode(inArray); }
            catch (FormatException) { refused = true; }
            CheckTrue("a Failure as an array element is refused", refused);
        }

        // Corrupt messages must be refused with a FormatException, never misread or crash.
        private static void TestMalformed()
        {
            byte[] good = WireFormat.Encode(new object[] { 1.0, "abc", new object[] { 2.0 } });
            Refused("empty", new byte[0]);
            Refused("too short", new byte[10]);
            Refused("wrong magic", Mutate(good, 3, (byte)'1'));
            Refused("truncated", Truncate(good, good.Length - 8));
            Refused("extra bytes", Extend(good, 8));
            Refused("rank 33", Mutate(good, 4, 33));
            Refused("huge dimension", WithInt64(good, 24, long.MaxValue));
            Refused("negative dimension", WithInt64(good, 24, -1));
            Refused("nchars too big", WithInt64(good, 8, 1000));
            Refused("unknown tag", Mutate(good, 32, 99));
            Refused("string out of range", WithInt64(good, 48, 0L | (50L << 32)));
            Refused("nested out of range", WithInt64(good, 56, 0L | (5000L << 32)));
            Refused("nested misaligned", WithInt64(good, 56, 3L | (64L << 32)));
            byte[] range = RangeMessage(0, 1, 1);
            Refused("range of length 0", range);
            // Two nested values sharing bytes, which would let a small message decode to an enormous one.
            byte[] two = WireFormat.Encode(new object[] { new object[] { 1.0 }, new object[] { 2.0 } });
            Refused("nested values sharing bytes", WithInt64(two, 48, BitConverter.ToInt64(two, 40)));
        }

        private static void Refused(string label, byte[] b)
        {
            bool refused = false;
            try { WireFormat.Decode(b, Vba); }
            catch (FormatException) { refused = true; }
            catch (Exception ex) { Console.WriteLine("  (" + label + ": " + ex.GetType().Name + ": " + ex.Message + ")"); }
            CheckTrue("malformed message refused: " + label, refused);
        }

        private static byte[] Mutate(byte[] b, int pos, byte value) { var c = (byte[])b.Clone(); c[pos] = value; return c; }
        private static byte[] WithInt64(byte[] b, int pos, long value) { var c = (byte[])b.Clone(); Buffer.BlockCopy(BitConverter.GetBytes(value), 0, c, pos, 8); return c; }
        private static byte[] Truncate(byte[] b, int length) { var c = new byte[length]; Buffer.BlockCopy(b, 0, c, 0, length); return c; }
        private static byte[] Extend(byte[] b, int extra) { var c = new byte[b.Length + extra]; Buffer.BlockCopy(b, 0, c, 0, b.Length); return c; }

        private static void RoundTrip(string label, object value)
        {
            object decoded = WireFormat.Decode(WireFormat.Encode(value), Vba);
            CheckTrue(label + " round-trip", Equals(decoded, value) || (value is double && double.IsNaN((double)value) && decoded is double && double.IsNaN((double)decoded)));
        }

        private static void RoundTripArray(string label, object[] value)
        {
            var decoded = WireFormat.Decode(WireFormat.Encode(value), Vba) as Array;
            bool ok = decoded != null && decoded.Rank == 1 && decoded.Length == value.Length;
            for (int i = 0; ok && i < value.Length; i++)
                if (!Equals(decoded.GetValue(i), value[i])) ok = false;
            CheckTrue(label + " round-trip", ok);
        }

        private static void Check(string label, object actual, object expected)
        {
            CheckTrue(label, Equals(actual, expected));
        }

        private static void CheckTrue(string label, bool condition)
        {
            if (condition)
            {
                _pass++;
            }
            else
            {
                _fail++;
                Console.WriteLine("FAIL: " + label);
            }
        }
    }
}
