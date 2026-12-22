using System;
using System.IO;
using CallFromExcel.AddIn;

namespace CallFromExcel.AddIn.TestHarness
{
    // Cross-validates WireFormat against the REAL Julia process (not just self-consistency):
    // launches Julia with this working copy's CallFromExcel, round-trips a battery of values through
    // identity() over HTTP, and checks the result matches the original. This exercises Julia's actual
    // decode_from_xl/encode_for_xl (src/wireformat.jl), not a re-implementation of them. Julia is
    // asked to exit at the end.
    internal static class JuliaCrossValidation
    {
        private static int _pass;
        private static int _fail;

        private static readonly WireFormat.DecodeOptions Vba = new WireFormat.DecodeOptions();

        public static bool RunAll()
        {
            _pass = 0;
            _fail = 0;

            string repo = RepoRoot();
            Console.WriteLine("Launching Julia (--project=" + repo + ") ...");
            string launchResult = JuliaLaunch.Launch(commandLineOptions: "--project=" + repo);
            Console.WriteLine("Launch result: " + launchResult);

            try
            {
                RoundTripViaJulia("Double", 3.14159);
                RoundTripViaJulia("Negative double", -2.5);
                RoundTripViaJulia("Integer-valued double", 42.0);
                RoundTripViaJulia("String", "Hello from C#!");
                RoundTripViaJulia("Non-ASCII string", "h\u00e9llo \u00a3 \U0001F600");
                RoundTripViaJulia("Empty string", "");
                RoundTripViaJulia("Boolean true", true);
                RoundTripViaJulia("Boolean false", false);
                RoundTripViaJulia("Int32 (Long)", 123456);
                RoundTripViaJulia("Int16 (Integer)", (short)999);
                RoundTripViaJulia("Byte", (byte)250);
                RoundTripViaJulia("Single", 1.5f);
                RoundTripViaJulia("Int64 (LongLong)", 9876543210L);
                RoundTripViaJulia("Empty", null);
                RoundTripViaJulia("Error", new ExcelErrorValue(2042));
                RoundTripViaJulia("Date only", new DateTime(2025, 12, 22));
                RoundTripViaJulia("DateTime with time", new DateTime(2025, 12, 22, 14, 30, 0));
                RoundTripViaJulia("1-D Double array", new object[] { 1.0, 2.0, 3.0, 4.0 });
                RoundTripViaJulia("1-D String array", new object[] { "a", "bb", "ccc" });
                RoundTripViaJulia("1-D mixed array", new object[] { 1.0, "two", true, null, 5L });
                RoundTripViaJulia("2-D mixed array", new object[,] { { 1.0, "a" }, { true, null } });
                RoundTripViaJulia("nested array", new object[] { new object[] { 1.0, "x" }, "y" });
                var dict = new JuliaDictionary();
                dict.Add("a", 1.0);
                RoundTripViaJulia("Dictionary", dict);
            }
            finally
            {
                try { JuliaHttpClient.Post("exit()", "/eval"); } catch (Exception) { }
            }

            Console.WriteLine();
            Console.WriteLine(_pass + " passed, " + _fail + " failed (Julia cross-validation).");
            return _fail == 0;
        }

        // The repository this harness was built from: the folder above it that has Project.toml.
        private static string RepoRoot()
        {
            for (var dir = new DirectoryInfo(AppDomain.CurrentDomain.BaseDirectory); dir != null; dir = dir.Parent)
            {
                if (File.Exists(Path.Combine(dir.FullName, "Project.toml"))) return dir.FullName.Replace('\\', '/');
            }
            throw new InvalidOperationException("Can't find the repository (Project.toml) above " + AppDomain.CurrentDomain.BaseDirectory);
        }

        private static void RoundTripViaJulia(string label, object value)
        {
            try
            {
                byte[] reply = JuliaHttpClient.Post(WireFormat.EncodeCall("identity", new[] { value }, null), "/call");
                object result = WireFormat.Decode(reply, Vba);
                if (DeepEquals(result, value))
                {
                    _pass++;
                }
                else
                {
                    _fail++;
                    Console.WriteLine("FAIL: " + label + " -- got back " + Describe(result));
                }
            }
            catch (Exception ex)
            {
                _fail++;
                Console.WriteLine("FAIL: " + label + " -- exception: " + ex.Message);
            }
        }

        private static bool DeepEquals(object a, object b)
        {
            if (a == null && b == null) return true;
            if (a == null || b == null) return false;
            if (a is ExcelErrorValue ea && b is ExcelErrorValue eb) return ea.Code == eb.Code;
            if (a is JuliaDictionary da && b is JuliaDictionary db)
            {
                if (da.Count != db.Count) return false;
                var ia = da.Entries.GetEnumerator();
                var ib = db.Entries.GetEnumerator();
                while (ia.MoveNext() && ib.MoveNext())
                {
                    if (!DeepEquals(ia.Current.Key, ib.Current.Key) || !DeepEquals(ia.Current.Value, ib.Current.Value)) return false;
                }
                return true;
            }
            if (a is Array arrA && b is Array arrB)
            {
                if (arrA.Rank != arrB.Rank || arrA.Length != arrB.Length) return false;
                var ea2 = arrA.GetEnumerator();
                var eb2 = arrB.GetEnumerator();
                while (ea2.MoveNext() && eb2.MoveNext())
                {
                    if (!DeepEquals(ea2.Current, eb2.Current)) return false;
                }
                return true;
            }
            return a.Equals(b);
        }

        private static string Describe(object v)
        {
            if (v == null) return "null";
            var a = v as Array;
            if (a != null) return v.GetType().Name + " of " + a.Length;
            return v.GetType().Name + " " + v;
        }
    }
}
