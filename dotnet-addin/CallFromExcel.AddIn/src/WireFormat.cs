using System;
using System.Collections.Generic;
using System.Globalization;
using System.Reflection;
using System.Text;

namespace CallFromExcel.AddIn
{
    // The CallFromExcel wire format: how values travel between the add-in and Julia - a call's
    // function name and arguments, and every reply. Specified at the top of src/wireformat.jl,
    // which this mirrors. In short, a value is one message, little-endian:
    //
    //   "XLB2", UInt32 rank (0-32, 0 for a single value), Int64 nchars, Int64 nblob, Int64 dims[rank],
    //   UInt8 tags[n] (zero-padded to a multiple of 8), UInt64 slots[n], UTF-16 chars[nchars]
    //   (zero-padded to a multiple of 8), blobs[nblob] (nested messages, each 8-aligned).
    //
    // Tags: 0 Empty, 1 Double, 2 String, 3 Boolean, 4 Error, 5 LongLong, 6 Long, 7 Integer, 8 Byte,
    // 9 Single, 10 Date, 11 DateTime, 12 Null, 13 Handle, 14 Nested, 15 Dict, 16 IntRange, 17 Failure.
    //
    // .NET <-> VBA Variant type mapping:
    //   null <-> Empty   DBNull.Value <-> Null   ExcelErrorValue <-> a VBA error (CVErr)
    //   double, string, bool, short (Integer), int (Long), byte, float (Single), long (LongLong),
    //   DateTime (Date), JuliaDictionary or a Scripting.Dictionary <-> Dictionary,
    //   System.Array (any rank up to 32, .NET's limit, any lower bounds, any of the above element types),
    //   JuliaHandleRef -> Handle (encode only).
    //
    // This file must not refer to any Excel-DNA type: the COM server (ComServer.cs) uses it when VBA
    // creates it with CreateObject, when Excel-DNA's assembly may not be loadable. Callers convert
    // Excel-DNA's own values with an element mapper when encoding, and say what Empty and errors
    // decode to.
    public static class WireFormat
    {
        public const byte TagEmpty = 0, TagDouble = 1, TagString = 2, TagBool = 3, TagError = 4,
            TagInt64 = 5, TagInt32 = 6, TagInt16 = 7, TagUInt8 = 8, TagFloat32 = 9, TagDate = 10,
            TagDateTime = 11, TagNull = 12, TagHandle = 13, TagNested = 14, TagDict = 15,
            TagIntRange = 16, TagFailure = 17, TagLast = 17;

        private const int MaxDepth = 64;
        private const int MaxRank = 32;     // the most dimensions a .NET array can have

        private static int Pad8(int n) { return (n + 7) & ~7; }
        private static long Pad8(long n) { return (n + 7) & ~7L; }

        public static bool IsMessage(byte[] b)
        {
            return b != null && b.Length >= 24 && b[0] == (byte)'X' && b[1] == (byte)'L' && b[2] == (byte)'B' && b[3] == (byte)'2';
        }

        // ---------------------------------------------------------------------------------------
        // Encoding

        // A call: a rank-1 array of the function's name, then its arguments. Returned as the
        // pieces to send one after the other - the call's own message, then each array or
        // dictionary argument's message - so a big argument is never copied into a new array.
        // map converts each element of an array argument first (see Encode); the arguments
        // themselves are the caller's to convert. threads: see Encode.
        public static byte[][] EncodeCall(string function, object[] args, Func<object, object> map, bool threads = true)
        {
            var elements = new object[1 + args.Length];
            elements[0] = function;
            var nested = new List<byte[]>();
            for (int i = 0; i < args.Length; i++)
            {
                object v = args[i];
                if (IsNestedValue(v))
                {
                    byte[] message = Encode(v, map, threads);
                    nested.Add(message);
                    elements[i + 1] = new PreEncoded(message);
                }
                else
                {
                    elements[i + 1] = v;
                }
            }
            byte[] outer = EncodeElements(new Flat(elements), elements.Length, new long[] { elements.Length }, null, true, false);
            var pieces = new byte[1 + nested.Count][];
            pieces[0] = outer;
            for (int i = 0; i < nested.Count; i++) pieces[i + 1] = nested[i];
            return pieces;
        }

        // Encodes value as one message. map (or null) converts every value first - the value
        // itself, and each element of an array - e.g. a worksheet's blank cell to null. threads:
        // whether a big array may be encoded in parallel - not for one that may hold COM objects
        // (a VBA array of Scripting.Dictionary...), which only the thread that has them may use.
        public static byte[] Encode(object value, Func<object, object> map = null, bool threads = true)
        {
            if (map != null) value = map(value);
            var arr = value as Array;
            if (arr != null) return EncodeArray(arr, map, threads);
            if (value is JuliaDictionary || IsComDictionary(value)) return EncodeDictionary(value, map, threads);
            return EncodeElements(new Flat(new[] { value }), 1, new long[0], null, false, false);
        }

        private static bool IsNestedValue(object v)
        {
            return v is Array || v is JuliaDictionary || IsComDictionary(v);
        }

        // A Scripting.Dictionary passed in from VBA arrives as a generic __ComObject RCW (this
        // project doesn't reference the Scripting library), read by late-bound reflection.
        private static bool IsComDictionary(object v)
        {
            return v != null && v.GetType().IsCOMObject;
        }

        private static byte[] EncodeArray(Array arr, Func<object, object> map, bool threads)
        {
            int rank = arr.Rank;
            if (rank > MaxRank) throw new NotSupportedException("Cannot send arrays with more than " + MaxRank + " dimensions");
            var dims = new long[rank];
            var lb = new int[rank];
            long total = 1;
            for (int d = 0; d < rank; d++)
            {
                lb[d] = arr.GetLowerBound(d);
                dims[d] = arr.GetLength(d);
                total *= dims[d];
            }
            if (total > int.MaxValue) throw new NotSupportedException("Too many elements to send in one array");
            int n = (int)total;

            // An n x 1 array is sent as a vector, as a single-column range arrives in Julia.
            long[] wireDims = rank == 2 && dims[1] == 1 ? new[] { dims[0] } : dims;

            // Zero-based object[,] and object[] - every worksheet range, from Excel-DNA - are read in
            // place. Anything else (a VBA array with other lower bounds, a typed double[]...) is first
            // copied to a column-major object[].
            Elements source;
            var a2 = arr as object[,];
            if (a2 != null && lb[0] == 0 && lb[1] == 0) source = new Matrix(a2);
            else if (arr is object[]) source = new Flat((object[])arr);
            else source = new Flat(Flatten(arr, lb, dims));
            return EncodeElements(source, n, wireDims, map, false, threads);
        }

        private static object[] Flatten(Array arr, int[] lb, long[] dims)
        {
            int rank = arr.Rank;
            var flat = new object[arr.Length];
            var idx = (int[])lb.Clone();
            for (int k = 0; k < flat.Length; k++)
            {
                flat[k] = arr.GetValue(idx);
                for (int d = 0; d < rank; d++)       // column-major: dimension 0 fastest
                {
                    idx[d]++;
                    if (idx[d] < lb[d] + dims[d]) break;
                    idx[d] = lb[d];
                }
            }
            return flat;
        }

        // A dictionary: rank 0, its keys and values alternating in a nested rank-1 array.
        private static byte[] EncodeDictionary(object dict, Func<object, object> map, bool threads)
        {
            var kv = new List<object>();
            var jd = dict as JuliaDictionary;
            if (jd != null)
            {
                foreach (var e in jd.Entries) { kv.Add(e.Key); kv.Add(e.Value); }
            }
            else
            {
                Type t = dict.GetType();
                int count;
                try
                {
                    count = Convert.ToInt32(t.InvokeMember("Count", BindingFlags.GetProperty, null, dict, null), CultureInfo.InvariantCulture);
                }
                catch (Exception)
                {
                    throw new NotSupportedException("Cannot send a value of type " + t.Name);
                }
                if (count > 0)
                {
                    var keys = (Array)t.InvokeMember("Keys", BindingFlags.InvokeMethod, null, dict, null);
                    foreach (object key in keys)
                    {
                        kv.Add(key);
                        kv.Add(t.InvokeMember("Item", BindingFlags.GetProperty, null, dict, new[] { key }));
                    }
                }
            }
            byte[] inner = Encode(kv.ToArray(), map, threads);
            byte[] b = Alloc(new long[0], 1, 0, inner.Length);
            int s = Offsets(0, 1, 0, out int c, out int blobs);
            b[24] = TagDict;
            WriteInt64(b, s, (long)inner.Length << 32);
            Buffer.BlockCopy(inner, 0, b, blobs, inner.Length);
            return b;
        }

        // The elements of a message being built: read by linear (column-major) index.
        private abstract class Elements
        {
            public abstract object Get(int k);
        }

        private sealed class Flat : Elements
        {
            private readonly object[] _a;
            public Flat(object[] a) { _a = a; }
            public override object Get(int k) { return _a[k]; }
        }

        private sealed class Matrix : Elements
        {
            private readonly object[,] _a;
            private readonly int _rows;
            public Matrix(object[,] a) { _a = a; _rows = a.GetLength(0); }
            public override object Get(int k) { return _a[k % _rows, k / _rows]; }
        }

        // An argument of a call already encoded on its own (EncodeCall), placed as Nested.
        private sealed class PreEncoded
        {
            public readonly byte[] Message;
            public PreEncoded(byte[] message) { Message = message; }
        }

        // What pass 1 of EncodeElements kept of an element, for pass 2: a handle's key, or a nested
        // message.
        private sealed class Kept
        {
            public readonly Dictionary<int, object> Values = new Dictionary<int, object>();
        }

        // Encodes n elements with dimensions dims (none: a single value). Two passes over the
        // elements, per chunk, in parallel for a big array. Pass 1 sets each element's tag and slot
        // (a string's offset counted from its chunk's own start) and counts its chunk's chars and
        // nested bytes; pass 2 adds each chunk's start to its strings' and nested values' offsets,
        // and writes them. nestedAfter: the nested messages (PreEncoded) are sent after this
        // message rather than copied into it (EncodeCall), with nblob still counting them.
        private static byte[] EncodeElements(Elements source, int n, long[] dims, Func<object, object> map, bool nestedAfter, bool threads)
        {
            var tags = new byte[n];
            var slots = new long[n];
            int nc = threads ? Chunks(n) : 1;
            var chunkChars = new long[nc];
            var chunkBlob = new long[nc];
            var kept = new Kept[nc];
            ForEachChunk(nc, n, (ch, lo, hi) =>
            {
                long chars = 0, blob = 0;
                var keep = new Kept();
                for (int k = lo; k < hi; k++)
                {
                    object v = source.Get(k);
                    if (map != null) v = map(v);
                    byte tag;
                    long slot;
                    if (v is double)
                    {
                        double d = (double)v;
                        tag = TagDouble;
                        slot = BitConverter.DoubleToInt64Bits(d);
                    }
                    else if (v is string)
                    {
                        int len = ((string)v).Length;
                        tag = TagString;
                        slot = chars | ((long)len << 32);
                        chars += len;
                    }
                    else
                    {
                        tag = Scalar(v, out slot);
                        if (tag == TagHandle)
                        {
                            string key = ((JuliaHandleRef)v).Key;
                            keep.Values[k] = key;
                            slot = chars | ((long)key.Length << 32);
                            chars += key.Length;
                        }
                        else if (tag == TagNested)
                        {
                            byte[] message = v is PreEncoded ? ((PreEncoded)v).Message : Encode(v, map, threads);
                            keep.Values[k] = message;
                            slot = blob | ((long)message.Length << 32);
                            blob += message.Length;   // a message's length is a multiple of 8
                        }
                    }
                    tags[k] = tag;
                    slots[k] = slot;
                }
                chunkChars[ch] = chars;
                chunkBlob[ch] = blob;
                kept[ch] = keep;
            });

            var charBase = new long[nc];
            var blobBase = new long[nc];
            long nchars = 0, nblob = 0;
            for (int ch = 0; ch < nc; ch++)
            {
                charBase[ch] = nchars; nchars += chunkChars[ch];
                blobBase[ch] = nblob; nblob += chunkBlob[ch];
            }
            if (nchars > uint.MaxValue || nblob > uint.MaxValue) throw new NotSupportedException("Too much data to send in one value");

            byte[] b = Alloc(dims, n, nchars, nestedAfter ? 0 : nblob);
            if (nestedAfter) WriteInt64(b, 16, nblob);
            int s = Offsets(dims.Length, n, nchars, out int c, out int blobs);
            int t = 24 + 8 * dims.Length;
            ForEachChunk(nc, n, (ch, lo, hi) =>
            {
                int cpos = checked((int)(c + 2 * charBase[ch]));
                long bpos = blobs + blobBase[ch];
                Kept keep = kept[ch];
                for (int k = lo; k < hi; k++)
                {
                    byte tag = tags[k];
                    if (tag == TagString || tag == TagHandle)
                    {
                        slots[k] += charBase[ch];
                        string str = tag == TagString ? (string)(map != null ? map(source.Get(k)) : source.Get(k)) : (string)keep.Values[k];
                        cpos += Encoding.Unicode.GetBytes(str, 0, str.Length, b, cpos);
                    }
                    else if (tag == TagNested)
                    {
                        slots[k] += blobBase[ch];
                        if (!nestedAfter)
                        {
                            var message = (byte[])keep.Values[k];
                            Buffer.BlockCopy(message, 0, b, (int)bpos, message.Length);
                            bpos += message.Length;
                        }
                    }
                }
                Buffer.BlockCopy(tags, lo, b, t + lo, hi - lo);
                Buffer.BlockCopy(slots, 8 * lo, b, s + 8 * lo, 8 * (hi - lo));
            });
            return b;
        }

        // The tag and slot of a value other than a double or string; TagHandle and TagNested leave
        // the slot to the caller.
        private static byte Scalar(object v, out long slot)
        {
            slot = 0;
            if (v == null) return TagEmpty;
            if (v is bool) { slot = (bool)v ? 1 : 0; return TagBool; }
            if (v is ExcelErrorValue) { slot = ((ExcelErrorValue)v).Code; return TagError; }
            if (v is DBNull) return TagNull;
            if (v is int)
            {
                // A VBA CVErr(code) Variant (VT_ERROR) crossing COM into .NET arrives boxed as a plain
                // Int32 - .NET's default Variant marshaling has no distinct managed type for VT_ERROR.
                // Its SCODE is 0x800A0000 | code (as ComServer.MapToComError's own note explains), so
                // an int with those upper 16 bits can only plausibly be a CVErr value.
                int iv = (int)v;
                if (((uint)iv & 0xFFFF0000u) == 0x800A0000u) { slot = (uint)iv & 0xFFFFu; return TagError; }
                slot = iv;
                return TagInt32;
            }
            if (v is long) { slot = (long)v; return TagInt64; }
            if (v is short) { slot = (short)v; return TagInt16; }
            if (v is byte) { slot = (byte)v; return TagUInt8; }
            if (v is float) { slot = (uint)BitConverter.ToInt32(BitConverter.GetBytes((float)v), 0); return TagFloat32; }
            if (v is DateTime)
            {
                double serial = DateSerial.FromDateTime((DateTime)v);
                if (serial == Math.Floor(serial)) { slot = (long)serial; return TagDate; }
                slot = BitConverter.DoubleToInt64Bits(serial);
                return TagDateTime;
            }
            if (v is JuliaHandleRef) return TagHandle;
            if (v is PreEncoded || IsNestedValue(v)) return TagNested;
            if (v is decimal) throw new NotSupportedException("Cannot send Currency or Decimal values to Julia");
            throw new NotSupportedException("Cannot send a value of type " + v.GetType().Name + " to Julia");
        }

        // A message's buffer: header written, padding zeroed (the rest is written by the caller).
        private static byte[] Alloc(long[] dims, int n, long nchars, long nblob)
        {
            int s = Offsets(dims.Length, n, nchars, out int c, out int blobs);
            var b = new byte[checked(blobs + nblob)];
            b[0] = (byte)'X'; b[1] = (byte)'L'; b[2] = (byte)'B'; b[3] = (byte)'2';
            WriteInt32(b, 4, dims.Length);
            WriteInt64(b, 8, nchars);
            WriteInt64(b, 16, nblob);
            for (int d = 0; d < dims.Length; d++) WriteInt64(b, 24 + 8 * d, dims[d]);
            return b;   // new arrays are zeroed, which covers the padding
        }

        // The byte offsets of the slots (returned), chars (c) and blobs of a message.
        private static int Offsets(int rank, int n, long nchars, out int c, out int blobs)
        {
            int t = 24 + 8 * rank;
            int s = checked(t + Pad8(n));
            c = checked(s + 8 * n);
            blobs = checked((int)(c + Pad8(2 * nchars)));
            return s;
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

        // ---------------------------------------------------------------------------------------
        // Threading: n elements are split into Chunks(n) contiguous ranges [lo, hi), run in
        // parallel by ForEachChunk - one range, so no threads, below ParallelMin elements. Chunks
        // hold ~100,000 elements, not one per processor, so that free threads take on the remaining
        // chunks while other programs hold some cores. Worksheet functions run on Excel's main
        // thread, which waits here; the workers never touch Excel.
        private const int ParallelMin = 100000;

        private static int Chunks(int n)
        {
            return n < ParallelMin || Environment.ProcessorCount == 1 ? 1 : (n + 99999) / 100000;
        }

        private static void ForEachChunk(int nc, int n, Action<int, int, int> body)
        {
            if (nc == 1) { body(0, 0, n); return; }
            try
            {
                System.Threading.Tasks.Parallel.For(0, nc, ch => body(ch, (int)((long)ch * n / nc), (int)((long)(ch + 1) * n / nc)));
            }
            catch (AggregateException ae)
            {
                // The first failure as itself, not wrapped.
                System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(ae.InnerExceptions[0]).Throw();
            }
        }

        // ---------------------------------------------------------------------------------------
        // Decoding

        // How to decode a reply, for each place that receives one.
        public sealed class DecodeOptions
        {
            // Whether arrays may contain arrays, and dictionaries and arrays of more than 2
            // dimensions are allowed: only for VBA.
            public bool AllowNesting = true;
            // The most UTF-16 code units a string may have, plus 1 (Excel's 32,767 is 32768); 0 for
            // no limit. A single string may always have 32,767, as a worksheet cell can hold that.
            public int StringLengthLimit;
            // Whether a 1-D array becomes a column (an n x 1 array), as a worksheet shows it.
            public bool VectorToColumn;
            // For a worksheet: integers become Doubles, which is all a worksheet holds.
            public bool ForWorksheet;
            // What an Empty element decodes to (null, or Excel-DNA's ExcelEmpty.Value).
            public object Empty;
            // What an error decodes to, from its code (null: ExcelErrorValue).
            public Func<int, object> MapError;
        }

        private static readonly DecodeOptions Defaults = new DecodeOptions();

        // The message of a failed call or evaluation (a reply that is a Failure), else null.
        public static string FailureMessage(byte[] b)
        {
            if (!IsMessage(b) || BitConverter.ToInt32(b, 4) != 0 || b.Length < 40 || b[24] != TagFailure) return null;
            Reader r = Read(b, 0, b.Length);
            return r.String(BitConverter.ToInt64(b, r.Slots));
        }

        // Decodes a reply. A Failure throws JuliaException with its message.
        public static object Decode(byte[] b, DecodeOptions options = null)
        {
            return Decode(b, 0, b.Length, options ?? Defaults, 1);
        }

        private static void Malformed(string what)
        {
            throw new FormatException("Malformed wire-format message: " + what);
        }

        // A message's sections, after its header has been checked.
        private sealed class Reader
        {
            public byte[] B;
            public int Rank;
            public int[] Dims;
            public int N;
            public int Tags, Slots, Chars, Blobs;
            public long NChars, NBlob;
            public char[] CharArray;   // all the chars, copied once (see String)

            public byte Tag(int k) { return B[Tags + k]; }
            public long Slot(int k) { return BitConverter.ToInt64(B, Slots + 8 * k); }

            // Each string is cut from one copy of all the chars: much faster than an
            // Encoding.Unicode.GetString per string.
            public string String(long slot)
            {
                long off = (long)((ulong)slot & 0xFFFFFFFFUL), len = (long)((ulong)slot >> 32);
                if (off + len > NChars) Malformed("a string out of range");
                if (CharArray == null)
                {
                    var chars = new char[NChars];
                    Buffer.BlockCopy(B, Chars, chars, 0, (int)(2 * NChars));
                    CharArray = chars;
                }
                return new string(CharArray, (int)off, (int)len);
            }
        }

        private static Reader Read(byte[] b, int start, int len)
        {
            if (start < 0 || len < 24 || start + (long)len > b.Length || start % 8 != 0) Malformed("bad bounds");
            if (b[start] != (byte)'X' || b[start + 1] != (byte)'L' || b[start + 2] != (byte)'B' || b[start + 3] != (byte)'2') Malformed("no \"XLB2\" at the start");
            var r = new Reader { B = b };
            r.Rank = BitConverter.ToInt32(b, start + 4);
            r.NChars = BitConverter.ToInt64(b, start + 8);
            r.NBlob = BitConverter.ToInt64(b, start + 16);
            if (r.Rank < 0 || r.Rank > MaxRank) Malformed("rank " + r.Rank);
            if (len < 24 + 8 * r.Rank) Malformed("truncated header");
            r.Dims = new int[r.Rank];
            long n = 1;
            for (int d = 0; d < r.Rank; d++)
            {
                long dim = BitConverter.ToInt64(b, start + 24 + 8 * d);
                if (dim < 0 || dim > int.MaxValue) Malformed("dimension " + dim);
                r.Dims[d] = (int)dim;
                n *= dim;
                if (n > len) Malformed("dimensions too big for the message");
            }
            r.N = (int)n;
            if (r.NChars < 0 || r.NChars > uint.MaxValue || r.NBlob < 0 || r.NBlob > uint.MaxValue) Malformed("section sizes");
            long tags = start + 24 + 8L * r.Rank;
            long slots = tags + Pad8((long)r.N);
            long chars = slots + 8L * r.N;
            long blobs = chars + Pad8(2 * r.NChars);
            if (blobs + r.NBlob != start + (long)len) Malformed("length does not match its sections");
            r.Tags = (int)tags;
            r.Slots = (int)slots;
            r.Chars = (int)chars;
            r.Blobs = (int)blobs;

            // The nested values (and an integer range's three Int64s) must fill the blobs one after
            // another, in element order, as both encoders write them - so that no two share bytes,
            // which would let a small message decode to an enormous value.
            long pos = 0;
            for (int k = 0; k < r.N; k++)
            {
                byte tag = r.Tag(k);
                if (tag != TagNested && tag != TagDict && tag != TagIntRange) continue;
                long slot = r.Slot(k);
                if ((long)((ulong)slot & 0xFFFFFFFFUL) != pos) Malformed("nested values out of order");
                pos += Pad8((long)((ulong)slot >> 32));
            }
            if (pos != r.NBlob) Malformed("nested values that don't fill their section");
            return r;
        }

        private static object Decode(byte[] b, int start, int len, DecodeOptions o, int depth)
        {
            if (depth > MaxDepth) Malformed("nested more than " + MaxDepth + " deep");
            Reader r = Read(b, start, len);
            return r.Rank == 0 ? DecodeSingle(r, o, depth) : DecodeArray(r, o, depth);
        }

        // A rank-0 message: its one element, which can also be a dictionary, a range or a failure.
        private static object DecodeSingle(Reader r, DecodeOptions o, int depth)
        {
            byte tag = r.Tag(0);
            long slot = r.Slot(0);
            switch (tag)
            {
                case TagFailure:
                    string message = r.String(slot);
                    if (depth == 1) throw new JuliaException(message);
                    throw new FormatException("A failure can only be a whole reply, not an element");
                case TagDict:
                    if (!o.AllowNesting) throw new InvalidOperationException("Excel cannot display variables of type Dictionary");
                    // A rank-1 array: object[], or double[] when every key and value is a Double.
                    var kv = Nested(r, slot, o, depth) as Array;
                    if (kv == null || kv.Rank != 1 || kv.Length % 2 != 0) Malformed("a dictionary's keys and values");
                    var dict = new JuliaDictionary();
                    for (int i = 0; i < kv.Length; i += 2) dict.Add(kv.GetValue(i), kv.GetValue(i + 1));
                    return dict;
                case TagIntRange:
                    return IntRange(r, slot, o, depth);
                case TagString:
                    string s = r.String(slot);
                    if (o.StringLengthLimit > 0 && depth == 1 && s.Length > 32767) throw StringTooLong(s.Length, o.StringLengthLimit);
                    if (o.StringLengthLimit > 0 && depth > 1 && s.Length > o.StringLengthLimit - 1) throw StringTooLong(s.Length, o.StringLengthLimit);
                    return s;
                default:
                    return Element(r, tag, slot, o, depth);
            }
        }

        private static Exception StringTooLong(int length, int limit)
        {
            return new InvalidOperationException(
                "Data contains a string of length " + length.ToString("#,###", CultureInfo.InvariantCulture) +
                ", too long to be returned to an Excel worksheet" +
                (limit == 32768 ? ", for which the limit is 32,767" :
                    ", for which the limit is 32,767 for a string and " + (limit - 1).ToString("#,###", CultureInfo.InvariantCulture) + " for string elements of an array"));
        }

        // An array, or a dictionary, range or failure, inside an array or dictionary: only for VBA.
        private static void CheckNesting(DecodeOptions o, int depth)
        {
            if (depth > 1 && !o.AllowNesting) throw new InvalidOperationException("Excel cannot display arrays containing arrays");
        }

        private static object Nested(Reader r, long slot, DecodeOptions o, int depth)
        {
            long off = (long)((ulong)slot & 0xFFFFFFFFUL), len = (long)((ulong)slot >> 32);
            if (off + len > r.NBlob) Malformed("a nested value out of range");
            return Decode(r.B, (int)(r.Blobs + off), (int)len, o, depth + 1);
        }

        // An integer range: its length, first value and step (three Int64s), computed in Int64 so
        // that every element is exact.
        private static object IntRange(Reader r, long slot, DecodeOptions o, int depth)
        {
            CheckNesting(o, depth);
            long off = (long)((ulong)slot & 0xFFFFFFFFUL), len = (long)((ulong)slot >> 32);
            if (len != 24 || off % 8 != 0 || off + 24 > r.NBlob) Malformed("an integer range");
            long n = BitConverter.ToInt64(r.B, (int)(r.Blobs + off));
            long first = BitConverter.ToInt64(r.B, (int)(r.Blobs + off + 8));
            long step = BitConverter.ToInt64(r.B, (int)(r.Blobs + off + 16));
            if (n < 1 || n > int.MaxValue) Malformed("an integer range of length " + n);
            int count = (int)n;
            if (o.ForWorksheet)
            {
                // A double array, which Excel-DNA converts to Excel's format much faster than boxed values.
                if (!o.VectorToColumn)
                {
                    var doubles = new double[count];
                    for (int i = 0; i < count; i++) doubles[i] = first + i * step;
                    return doubles;
                }
                var column = new double[count, 1];
                for (int i = 0; i < count; i++) column[i, 0] = first + i * step;
                return column;
            }
            if (!o.VectorToColumn)
            {
                var boxed = new object[count];
                for (int i = 0; i < count; i++) boxed[i] = first + i * step;
                return boxed;
            }
            var boxedColumn = new object[count, 1];
            for (int i = 0; i < count; i++) boxedColumn[i, 0] = first + i * step;
            return boxedColumn;
        }

        private static object Element(Reader r, byte tag, long slot, DecodeOptions o, int depth)
        {
            switch (tag)
            {
                case TagDouble: return BitConverter.Int64BitsToDouble(slot);
                case TagString: return r.String(slot);
                case TagEmpty: return o.Empty;
                case TagBool: return slot != 0;
                case TagError: return o.MapError != null ? o.MapError((int)slot) : new ExcelErrorValue((int)slot);
                case TagInt64: return o.ForWorksheet ? (object)(double)slot : slot;
                case TagInt32: return (int)slot;
                case TagInt16: return (short)slot;
                case TagUInt8: return (byte)slot;
                case TagFloat32: return BitConverter.ToSingle(BitConverter.GetBytes((int)slot), 0);
                case TagDate: return DateSerial.ToDateTime(slot);
                case TagDateTime: return DateSerial.ToDateTime(BitConverter.Int64BitsToDouble(slot));
                case TagNull: return DBNull.Value;
                case TagHandle: return r.String(slot);
                case TagNested:
                    return Nested(r, slot, o, depth);   // which checks the nesting is allowed
                default:
                    Malformed("tag " + tag);
                    return null;
            }
        }

        private static object DecodeArray(Reader r, DecodeOptions o, int depth)
        {
            CheckNesting(o, depth);
            int n = r.N, rank = r.Rank;
            bool allDouble = n > 0, allInt64 = n > 0;
            bool hasStrings = false, hasLong = false;
            for (int k = 0; k < n; k++)
            {
                byte tag = r.B[r.Tags + k];
                if (tag > TagLast || tag == TagDict || tag == TagIntRange || tag == TagFailure) Malformed("tag " + tag + " in an array");
                if (tag != TagDouble) allDouble = false;
                if (tag != TagInt64) allInt64 = false;
                if (tag == TagString) hasStrings = true;
                if (tag == TagString && r.Slot(k) >> 32 > (o.StringLengthLimit > 0 ? o.StringLengthLimit - 1 : long.MaxValue)) hasLong = true;
            }
            if (hasLong)
            {
                for (int k = 0; k < n; k++)
                    if (r.Tag(k) == TagString && r.Slot(k) >> 32 > o.StringLengthLimit - 1) throw StringTooLong((int)(r.Slot(k) >> 32), o.StringLengthLimit);
            }

            if (rank > 2 && !o.AllowNesting) throw new InvalidOperationException("Excel cannot display arrays with more than 2 dimensions");
            if (n == 0)
            {
                if (rank == 1)
                {
                    if (!o.AllowNesting) throw new InvalidOperationException("Excel cannot display arrays with zero elements");
                    return new object[0];
                }
                throw new InvalidOperationException("Cannot create array of size zero");
            }

            // The shape: a vector, a matrix (a vector as a column, if asked), or rank 3 to 32.
            bool column = rank == 1 && o.VectorToColumn;
            int rows = r.Dims[0], cols = rank == 2 ? r.Dims[1] : 1;
            Type elementType = allDouble || (allInt64 && o.ForWorksheet) ? typeof(double) : typeof(object);
            Array result = rank == 1 && !column ? Array.CreateInstance(elementType, rows)
                : rank <= 2 ? Array.CreateInstance(elementType, rows, cols)
                : Array.CreateInstance(elementType, r.Dims);
            if (hasStrings) r.String(0L);   // copy the chars before the threads start, so they don't race to

            int nc = Chunks(n);
            if (elementType == typeof(double))
            {
                var d1 = result as double[];
                var d2 = result as double[,];
                ForEachChunk(nc, n, (ch, lo, hi) =>
                {
                    for (int k = lo; k < hi; k++)
                    {
                        long slot = BitConverter.ToInt64(r.B, r.Slots + 8 * k);
                        double v = allDouble ? BitConverter.Int64BitsToDouble(slot) : slot;
                        if (d1 != null) d1[k] = v;
                        else if (d2 != null) d2[k % rows, k / rows] = v;
                        else result.SetValue(v, Index(k, r.Dims));
                    }
                });
                return result;
            }
            var o1 = result as object[];
            var o2 = result as object[,];
            ForEachChunk(nc, n, (ch, lo, hi) =>
            {
                for (int k = lo; k < hi; k++)
                {
                    object v = Element(r, r.B[r.Tags + k], BitConverter.ToInt64(r.B, r.Slots + 8 * k), o, depth);
                    if (o1 != null) o1[k] = v;
                    else if (o2 != null) o2[k % rows, k / rows] = v;
                    else result.SetValue(v, Index(k, r.Dims));
                }
            });
            return result;
        }

        // The index of element k (column-major) of an array with dimensions dims.
        private static int[] Index(int k, int[] dims)
        {
            var idx = new int[dims.Length];
            for (int d = 0; d < dims.Length; d++)
            {
                idx[d] = k % dims[d];
                k /= dims[d];
            }
            return idx;
        }
    }
}
