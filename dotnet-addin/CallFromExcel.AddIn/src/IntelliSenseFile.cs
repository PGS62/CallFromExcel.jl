using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Xml;
using ExcelDna.Integration;

namespace CallFromExcel.AddIn
{
    // Full-length IntelliSense help for functions exposed from Julia. Excel-DNA cuts the
    // descriptions it registers to Excel's 255-character limit (253 for a function's), and
    // IntelliSense reads that registered copy. But IntelliSense also reads a file beside each
    // loaded .xll, with the same name ending ".intellisense.xml", whose descriptions have no
    // limit, and override the registered ones (checked 2026-11-30 against ExcelDna.IntelliSense
    // 1.9.0: ExcelDnaIntelliSenseProvider, XmlIntelliSenseProvider). So the Insert Function
    // dialog shows the shortened descriptions, and the tooltip as you type the full ones.
    //
    // IntelliSense only reads the file if it exists when the add-in loads, so AutoOpen writes
    // an empty one first (also clearing a previous session's functions); after that,
    // IntelliSenseServer.Refresh() re-reads it. All the Excel instances of a user share the
    // one file: a function registered in another Excel loses its full help in this one when
    // this one next writes the file, and shows the shortened descriptions instead.
    internal static class IntelliSenseFile
    {
        private const string Namespace = "http://schemas.excel-dna.net/intellisense/1.0";

        // What this Excel last wrote, so that an unchanged list doesn't refresh IntelliSense.
        private static string lastWritten;

        private static string FilePath => Path.ChangeExtension(ExcelDnaUtil.XllPath, ".intellisense.xml");

        internal class Function
        {
            internal string Name, Description;
            internal string[] ArgumentNames, ArgumentDescriptions;
        }

        // Writes the file listing these functions, if that differs from what this Excel last
        // wrote. Returns whether it wrote, for the caller to refresh IntelliSense. Failure to
        // write (the add-in in a read-only folder, say) only loses the full-length help.
        internal static bool Write(IList<Function> functions, out string error)
        {
            error = null;
            string xml = ToXml(functions);
            if (xml == lastWritten) return false;
            string path = FilePath;
            string temp = path + "." + System.Diagnostics.Process.GetCurrentProcess().Id + ".tmp";
            try
            {
                // Written whole, then put in place, so another Excel never reads half a file.
                File.WriteAllText(temp, xml, new UTF8Encoding(false));
                if (File.Exists(path)) File.Replace(temp, path, null);
                else File.Move(temp, path);
                lastWritten = xml;
                return true;
            }
            catch (Exception ex)
            {
                try { File.Delete(temp); } catch (Exception) { }
                error = ex.Message;
                return false;
            }
        }

        private static string ToXml(IList<Function> functions)
        {
            var sb = new StringBuilder();
            // NewLineHandling.Entitize keeps line breaks in attributes as &#xA;, which a
            // reader turns back into line breaks (a literal one in an attribute becomes a space).
            // No declaration: written to a string, it would say utf-16, but the file is UTF-8.
            var settings = new XmlWriterSettings { Indent = true, OmitXmlDeclaration = true, NewLineHandling = NewLineHandling.Entitize };
            using (var w = XmlWriter.Create(sb, settings))
            {
                w.WriteStartElement("IntelliSense", Namespace);
                w.WriteStartElement("FunctionInfo", Namespace);
                foreach (Function f in functions)
                {
                    w.WriteStartElement("Function", Namespace);
                    w.WriteAttributeString("Name", f.Name);
                    w.WriteAttributeString("Description", f.Description);
                    for (int k = 0; k < f.ArgumentNames.Length; k++)
                    {
                        w.WriteStartElement("Argument", Namespace);
                        w.WriteAttributeString("Name", f.ArgumentNames[k]);
                        w.WriteAttributeString("Description", k < f.ArgumentDescriptions.Length ? f.ArgumentDescriptions[k] : "");
                        w.WriteEndElement();
                    }
                    w.WriteEndElement();
                }
                w.WriteEndElement();
                w.WriteEndElement();
            }
            return sb.ToString();
        }
    }
}
