using System;
using System.Text;
using ExcelDna.Integration;

namespace CallFromExcel.AddIn
{
    // Binary wire format - PROTOTYPE (experimental branch). Not yet used by JuliaCall; timed
    // against the text format by the codec benchmark (CallFromExcel.AddIn.Bench). The format is
    // specified at the top of src/binary.jl (Julia side), in short:
    //
    //   "XLB1", UInt32 rank, Int64 dims[rank], UInt8 tags[n] (zero-padded to a multiple of 8),
    //   UInt64 slots[n], then UTF-16 chars to the end. Column-major, little-endian.
    //   Tags: 0 empty, 1 Double (slot = bits), 2 String (slot = offset | length << 32, in chars),
    //   3 Bool, 4 error (slot = code, e.g. 2042), 5 Int64 (Julia -> Excel only).
    //
    // A JuliaCall sends its function name and arguments as a call container (BuildCall), each
    // part either in the text format or, for a range, a binary array:
    //   "XLC1", UInt32 count, then per part: UInt32 kind (0 text, UTF-8; 1 binary array),
    //   UInt32 0, Int64 length, the bytes, zero bytes up to a multiple of 8.
    public static class WireFormatBinary
    {
        private const byte TagEmpty = 0, TagDouble = 1, TagString = 2, TagBool = 3, TagError = 4, TagInt = 5;

        // Whether JuliaCall uses the binary format (JuliaDiagSetWireFormat). Main thread only.
        public static bool UseForJuliaCall;

        // Thrown by Encode for a range holding an object handle, which this prototype sends
        // in the text format instead.
        public sealed class HandleInRangeException : NotSupportedException { }

        public static byte[] BuildCall(byte[][] parts, bool[] isBinary)
        {
            long total = 8;
            foreach (byte[] p in parts) total += 16 + Pad8L(p.Length);
            var b = new byte[checked((int)total)];
            b[0] = (byte)'X'; b[1] = (byte)'L'; b[2] = (byte)'C'; b[3] = (byte)'1';
            WriteInt32(b, 4, parts.Length);
            int pos = 8;
            for (int i = 0; i < parts.Length; i++)
            {
                WriteInt32(b, pos, isBinary[i] ? 1 : 0);
                WriteInt64(b, pos + 8, parts[i].Length);
                Buffer.BlockCopy(parts[i], 0, b, pos + 16, parts[i].Length);
                pos += 16 + (int)Pad8L(parts[i].Length);
            }
            return b;
        }

        private static long Pad8L(long n) { return (n + 7) & ~7L; }

        public static bool IsBinary(byte[] b)
        {
            return b.Length >= 8 && b[0] == (byte)'X' && b[1] == (byte)'L' && b[2] == (byte)'B' && b[3] == (byte)'1';
        }

        private static int Pad8(int n) { return (n + 7) & ~7; }

        // Encodes a worksheet range as Excel-DNA passes it (a 0-based object[,]): Doubles,
        // strings, Booleans, blanks (ExcelEmpty/ExcelMissing or null) and errors (ExcelError
        // or ExcelErrorValue). Anything else is an error in this prototype.
        public static byte[] Encode(object[,] a)
        {
            return Encode(a, false);
        }

        // checkHandles: throw HandleInRangeException for a string that is an object handle.
        public static byte[] Encode(object[,] a, bool checkHandles)
        {
            int rows = a.GetLength(0), cols = a.GetLength(1);
            int n = checked(rows * cols);
            var tags = new byte[n];
            var slots = new long[n];
            long nchars = 0;
            int k = 0;
            for (int j = 0; j < cols; j++)          // column-major
            {
                for (int i = 0; i < rows; i++, k++)
                {
                    object v = a[i, j];
                    if (v is double)
                    {
                        tags[k] = TagDouble;
                        slots[k] = BitConverter.DoubleToInt64Bits((double)v);
                    }
                    else if (v is string)
                    {
                        if (checkHandles && HandlePattern.TryGetKey((string)v, out string key)) throw new HandleInRangeException();
                        int len = ((string)v).Length;
                        if (nchars + len > uint.MaxValue) throw new NotSupportedException("Strings too long for the binary wire format");
                        tags[k] = TagString;
                        slots[k] = (long)((ulong)nchars | ((ulong)len << 32));
                        nchars += len;
                    }
                    else if (v is bool)
                    {
                        tags[k] = TagBool;
                        slots[k] = (bool)v ? 1 : 0;
                    }
                    else if (v == null || v is ExcelEmpty || v is ExcelMissing)
                    {
                        tags[k] = TagEmpty;
                    }
                    else if (v is ExcelError)
                    {
                        tags[k] = TagError;
                        slots[k] = 2000 + (int)(ExcelError)v;
                    }
                    else if (v is ExcelErrorValue)
                    {
                        tags[k] = TagError;
                        slots[k] = ((ExcelErrorValue)v).Code;
                    }
                    else
                    {
                        throw new NotSupportedException("Binary wire format prototype: cannot encode a " + v.GetType().Name);
                    }
                }
            }

            int t = 8 + 8 * 2, s = t + Pad8(n), c = s + 8 * n;
            var b = new byte[checked(c + 2 * nchars)];
            WriteHeader(b, rows, cols);
            Buffer.BlockCopy(tags, 0, b, t, n);
            Buffer.BlockCopy(slots, 0, b, s, 8 * n);
            int pos = c;
            for (int j = 0; j < cols; j++)
            {
                for (int i = 0; i < rows; i++)
                {
                    var str = a[i, j] as string;
                    if (str != null) pos += Encoding.Unicode.GetBytes(str, 0, str.Length, b, pos);
                }
            }
            return b;
        }

        private static void WriteHeader(byte[] b, int rows, int cols)
        {
            b[0] = (byte)'X'; b[1] = (byte)'L'; b[2] = (byte)'B'; b[3] = (byte)'1';
            WriteInt32(b, 4, 2);
            WriteInt64(b, 8, rows);
            WriteInt64(b, 16, cols);
        }

        private static void WriteInt32(byte[] b, int pos, int v)
        {
            b[pos] = (byte)v; b[pos + 1] = (byte)(v >> 8); b[pos + 2] = (byte)(v >> 16); b[pos + 3] = (byte)(v >> 24);
        }

        private static void WriteInt64(byte[] b, int pos, long v)
        {
            WriteInt32(b, pos, (int)v);
            WriteInt32(b, pos + 4, (int)(v >> 32));
        }

        // Decodes a reply for a worksheet, as JuliaCall needs it: a rank-1 array becomes a column;
        // all Doubles give double[,], anything else object[,] of double, string, bool, null (empty)
        // and ExcelErrorValue (mapped to Excel-DNA errors later, as for the text format).
        public static object Decode(byte[] b)
        {
            return Decode(b, 0, null, null);
        }

        // For JuliaCall: stringLengthLimit as WireFormatDecode.Decode's; errors become
        // mapError(code) instead of ExcelErrorValue, and empty elements empty instead of null,
        // so the result needs no second pass to become Excel-DNA's values.
        public static object Decode(byte[] b, int stringLengthLimit, Func<int, object> mapError, object empty)
        {
            if (!IsBinary(b)) throw new FormatException("Not in the binary wire format");
            int rank = BitConverter.ToInt32(b, 4);
            if (rank < 1 || rank > 2) throw new FormatException("Binary wire format: a worksheet takes rank 1 or 2, not " + rank);
            long rows = BitConverter.ToInt64(b, 8);
            long cols = rank == 2 ? BitConverter.ToInt64(b, 16) : 1;
            int n = checked((int)(rows * cols));
            int t = 8 + 8 * rank, s = t + Pad8(n), c = s + 8 * n;
            if (b.Length < c || ((b.Length - c) & 1) != 0) throw new FormatException("Binary wire format: length does not match the dimensions");
            long nchars = (b.Length - c) / 2;

            bool allDouble = true;
            for (int k = 0; k < n; k++)
            {
                byte tg = b[t + k];
                if (tg > TagInt) throw new FormatException("Binary wire format: unknown tag " + tg);
                if (tg != TagDouble) allDouble = false;
            }

            int r = (int)rows, q = (int)cols;
            if (allDouble)
            {
                var d = new double[r, q];
                int k = 0;
                for (int j = 0; j < q; j++)
                    for (int i = 0; i < r; i++, k++)
                        d[i, j] = BitConverter.ToDouble(b, s + 8 * k);
                return d;
            }

            // All the strings' chars in one copy; each string is then cut from it (much faster
            // than an Encoding.Unicode.GetString per element).
            var chars = new char[nchars];
            Buffer.BlockCopy(b, c, chars, 0, (int)(2 * nchars));

            var o = new object[r, q];
            int m = 0;
            for (int j = 0; j < q; j++)
            {
                for (int i = 0; i < r; i++, m++)
                {
                    long slot = BitConverter.ToInt64(b, s + 8 * m);
                    switch (b[t + m])
                    {
                        case TagDouble: o[i, j] = BitConverter.Int64BitsToDouble(slot); break;
                        case TagString:
                            long off = (long)((ulong)slot & 0xFFFFFFFFUL), len = (long)((ulong)slot >> 32);
                            if (off + len > nchars) throw new FormatException("Binary wire format: string out of range");
                            if (stringLengthLimit > 0 && len >= stringLengthLimit)
                            {
                                // As WireFormatDecode reports it.
                                throw new InvalidOperationException(
                                    "Data contains a string of length " + len.ToString("#,###", System.Globalization.CultureInfo.InvariantCulture) +
                                    ", too long to be returned to an Excel worksheet, for which the limit is 32,767");
                            }
                            o[i, j] = new string(chars, (int)off, (int)len);
                            break;
                        case TagBool: o[i, j] = slot != 0; break;
                        case TagError: o[i, j] = mapError != null ? mapError((int)slot) : new ExcelErrorValue((int)slot); break;
                        case TagInt: o[i, j] = (double)slot; break;
                        default: o[i, j] = empty; break;
                    }
                }
            }
            return o;
        }
    }
}
