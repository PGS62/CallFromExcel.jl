using System;
using System.Text;

namespace CallFromExcel.AddIn.Bench
{
    // The benchmark payloads, each a rows x cols range as Excel-DNA hands it to JuliaCall
    // (a 0-based object[,] of boxed doubles and strings). Generated from a fixed seed, so the
    // encode and decode steps (separate processes) build identical data.
    internal static class Payloads
    {
        public static readonly string[] Names = { "doubles", "table", "text", "text_unicode" };

        public static object[,] Make(string name, int rows, int cols)
        {
            var rnd = new Random(20261221);
            var a = new object[rows, cols];
            for (int j = 0; j < cols; j++)
                for (int i = 0; i < rows; i++)
                    a[i, j] = Element(name, rnd, i, j);
            return a;
        }

        private static object Element(string name, Random rnd, int i, int j)
        {
            switch (name)
            {
                // All Doubles: the message's slots are the numbers themselves.
                case "doubles": return rnd.NextDouble();
                // Column 1 text ids, the rest Doubles: encoded as "*" (a typical data table).
                case "table": return j == 0 ? (object)("Item" + (i + 1).ToString("D7")) : rnd.NextDouble();
                // Short ASCII words.
                case "text": return Word(rnd, false);
                // Short words, about one in five with a non-ASCII character (2 bytes in UTF-8,
                // the case that makes Julia's decoder step through characters).
                case "text_unicode": return Word(rnd, true);
                default: throw new ArgumentException("unknown payload " + name);
            }
        }

        private const string Accented = "\u00e9\u00fc\u00df\u00f1\u00e5\u00a3";   // e-acute, u-umlaut, sharp s, n-tilde, a-ring, pound

        private static string Word(Random rnd, bool unicode)
        {
            int len = 3 + rnd.Next(10);
            var sb = new StringBuilder(len);
            for (int k = 0; k < len; k++) sb.Append((char)('a' + rnd.Next(26)));
            if (unicode && rnd.Next(5) == 0) sb[rnd.Next(len)] = Accented[rnd.Next(Accented.Length)];
            return sb.ToString();
        }
    }
}
