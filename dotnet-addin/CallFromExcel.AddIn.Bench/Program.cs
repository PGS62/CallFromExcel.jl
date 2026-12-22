using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;

namespace CallFromExcel.AddIn.Bench
{
    // Times the add-in's wire-format codecs on large payloads, outside Excel.
    //
    //   Bench.exe encode <dir> [rows] [cols] [runs]
    //       Builds each payload (as Excel-DNA would hand JuliaCall a range: a 0-based object[,]),
    //       times encoding it to the bytes sent to Julia, and writes those bytes to
    //       <dir>\<payload>.<format>.cs.wire for bench\codec_bench.jl to decode.
    //   Bench.exe decode <dir> [rows] [cols] [runs]
    //       Times decoding each <dir>\<payload>.<format>.jl.wire (Julia's encoding of what it
    //       decoded, i.e. the reply to an identity call) as JuliaCall decodes a reply, and checks
    //       the result against the original payload.
    //
    // Results are appended to <dir>\results.csv. bench\Run-CodecBench.ps1 runs both steps and
    // the Julia step in between, and prints the table.
    internal static class Program
    {
        // The wire format (WireFormat.cs, src/wireformat.jl); a name, as the results and file names
        // carry one.
        private static readonly string[] Formats = { "wire" };

        // As JuliaCall decodes a reply for a worksheet (JuliaFunctions.cs), less Excel-DNA's values.
        private static readonly WireFormat.DecodeOptions Worksheet = new WireFormat.DecodeOptions
        {
            AllowNesting = false, StringLengthLimit = 32768, VectorToColumn = true, ForWorksheet = true,
        };

        private static int Main(string[] args)
        {
            if (args.Length < 2 || (args[0] != "encode" && args[0] != "decode"))
            {
                Console.Error.WriteLine("usage: Bench.exe encode|decode <dir> [rows] [cols] [runs]");
                return 2;
            }
            string dir = args[1];
            int rows = args.Length > 2 ? int.Parse(args[2], CultureInfo.InvariantCulture) : 1000000;
            int cols = args.Length > 3 ? int.Parse(args[3], CultureInfo.InvariantCulture) : 10;
            int runs = args.Length > 4 ? int.Parse(args[4], CultureInfo.InvariantCulture) : 5;
            Directory.CreateDirectory(dir);
            string csv = Path.Combine(dir, "results.csv");

            bool ok = true;
            foreach (string payload in Payloads.Names)
            {
                object[,] data = Payloads.Make(payload, rows, cols);
                foreach (string format in Formats)
                {
                    if (args[0] == "encode") RunEncode(dir, csv, payload, format, data, runs);
                    else ok &= RunDecode(dir, csv, payload, format, data, runs);
                }
            }
            return ok ? 0 : 1;
        }

        private static void RunEncode(string dir, string csv, string payload, string format, object[,] data, int runs)
        {
            byte[] wire = null;
            var encode = new List<double>();
            for (int r = 0; r <= runs; r++)          // run 0 is a warm-up, not recorded
            {
                wire = null;
                Collect();
                var sw = Stopwatch.StartNew();
                wire = WireFormat.Encode(data);
                if (r > 0) encode.Add(sw.Elapsed.TotalMilliseconds);
            }
            File.WriteAllBytes(Path.Combine(dir, payload + "." + format + ".cs.wire"), wire);
            Report(csv, payload, format, "cs_encode", encode, wire.Length);
        }

        private static bool RunDecode(string dir, string csv, string payload, string format, object[,] expected, int runs)
        {
            string path = Path.Combine(dir, payload + "." + format + ".jl.wire");
            if (!File.Exists(path))
            {
                Console.Error.WriteLine("missing " + path + " (run bench\\codec_bench.jl first)");
                return false;
            }
            byte[] wire = File.ReadAllBytes(path);
            object result = null;
            var decode = new List<double>();
            for (int r = 0; r <= runs; r++)
            {
                result = null;
                Collect();
                var sw = Stopwatch.StartNew();
                result = WireFormat.Decode(wire, Worksheet);
                if (r > 0) decode.Add(sw.Elapsed.TotalMilliseconds);
            }
            Report(csv, payload, format, "cs_decode", decode, wire.Length);

            string problem = Compare(expected, result);
            if (problem != null) Console.Error.WriteLine(payload + "." + format + ": WRONG RESULT: " + problem);
            return problem == null;
        }

        private static string Compare(object[,] expected, object actual)
        {
            // object[,] in general; double[,] for a reply of all Doubles.
            var a = actual as Array;
            if (a == null || a.Rank != 2) return "result is " + (actual == null ? "null" : actual.GetType().Name) + ", not a 2-D array";
            int m = expected.GetLength(0), n = expected.GetLength(1);
            if (a.GetLength(0) != m || a.GetLength(1) != n)
                return "size " + a.GetLength(0) + "x" + a.GetLength(1) + ", expected " + m + "x" + n;
            for (int i = 0; i < m; i++)
                for (int j = 0; j < n; j++)
                {
                    object v = a.GetValue(i, j);
                    if (!Equals(expected[i, j], v))
                        return "element (" + i + "," + j + ") is " + v + ", expected " + expected[i, j];
                }
            return null;
        }

        private static void Collect()
        {
            GC.Collect();
            GC.WaitForPendingFinalizers();
            GC.Collect();
        }

        private static void Report(string csv, string payload, string format, string stage, List<double> times, long bytes)
        {
            var sorted = times.OrderBy(t => t).ToList();
            double min = sorted[0], median = sorted[sorted.Count / 2];
            Console.WriteLine(string.Format(CultureInfo.InvariantCulture, "{0,-14} {1,-7} {2,-14} min {3,8:0.0} ms  median {4,8:0.0} ms", payload, format, stage, min, median));
            bool header = !File.Exists(csv);
            using (var w = new StreamWriter(csv, append: true))
            {
                if (header) w.WriteLine("payload,format,stage,min_ms,median_ms,wire_bytes");
                w.WriteLine(string.Format(CultureInfo.InvariantCulture, "{0},{1},{2},{3:0.0},{4:0.0},{5}", payload, format, stage, min, median, bytes));
            }
        }
    }
}
