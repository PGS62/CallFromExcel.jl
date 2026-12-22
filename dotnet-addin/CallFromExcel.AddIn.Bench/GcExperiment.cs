using System;
using System.Diagnostics;
using System.IO;
using System.Runtime;

namespace CallFromExcel.AddIn.Bench
{
    // Bench.exe gcexp <dir> [payload]: how much of the binary decode of a reply (one creating
    // millions of objects, such as 10M strings) is garbage collection, and whether .NET's GC
    // latency modes or a no-GC region help. Decodes <dir>\<payload>.binary.jl.wire (from a codec
    // bench run) as JuliaCall does, several times per setting, keeping the previous result alive
    // as Excel would while it writes the spill.
    internal static class GcExperiment
    {
        public static int Run(string dir, string payload)
        {
            byte[] wire = File.ReadAllBytes(Path.Combine(dir, payload + ".binary.jl.wire"));
            Console.WriteLine("Server GC: " + GCSettings.IsServerGC + ", default latency mode: " + GCSettings.LatencyMode +
                ", processors: " + Environment.ProcessorCount + ", " + payload + " (" + wire.Length / (1024 * 1024) + " MB)");
            foreach (string mode in new[] { "default", "SustainedLowLatency", "LowLatency", "NoGCRegion" })
            {
                object previous = null;
                Console.WriteLine("--- " + mode);
                for (int run = 0; run < 5; run++)
                {
                    int g0 = GC.CollectionCount(0), g1 = GC.CollectionCount(1), g2 = GC.CollectionCount(2);
                    var sw = Stopwatch.StartNew();
                    GCLatencyMode saved = GCSettings.LatencyMode;
                    bool noGc = false;
                    object result;
                    try
                    {
                        if (mode == "SustainedLowLatency") GCSettings.LatencyMode = GCLatencyMode.SustainedLowLatency;
                        else if (mode == "LowLatency") GCSettings.LatencyMode = GCLatencyMode.LowLatency;
                        else if (mode == "NoGCRegion")
                        {
                            // The most a no-GC region allows on 64-bit workstation GC is the
                            // ephemeral segment size (256 MB); try that, else less.
                            foreach (long size in new long[] { 240L << 20, 200L << 20, 100L << 20 })
                            {
                                try { noGc = GC.TryStartNoGCRegion(size); if (noGc) break; }
                                catch (ArgumentOutOfRangeException) { }
                            }
                        }
                        result = WireFormatBinary.Decode(wire, 32768, null, null);
                    }
                    finally
                    {
                        // A region outgrown ends by itself, yet still has to be ended.
                        if (noGc) { try { GC.EndNoGCRegion(); } catch (InvalidOperationException) { } }
                        GCSettings.LatencyMode = saved;
                    }
                    sw.Stop();
                    Console.WriteLine(string.Format("run {0}: decode {1,7:0} ms   collections gen0 {2} gen1 {3} gen2 {4}{5}",
                        run, sw.Elapsed.TotalMilliseconds, GC.CollectionCount(0) - g0, GC.CollectionCount(1) - g1,
                        GC.CollectionCount(2) - g2, mode == "NoGCRegion" ? (noGc ? "  (no-GC region started)" : "  (no-GC region refused)") : ""));
                    previous = result;
                }
                GC.KeepAlive(previous);
                previous = null;
                GC.Collect();
            }
            return 0;
        }
    }
}
