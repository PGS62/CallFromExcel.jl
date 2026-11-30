using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;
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
    // The file lists the add-in's own functions, with their descriptions from the
    // documentation (docs/src/functions.md, embedded), and the functions exposed from Julia,
    // with their docstrings.
    //
    // IntelliSense only reads the file if it exists when the add-in loads, so AutoOpen writes
    // it first, with just the add-in's own functions (also clearing a previous session's
    // exposed ones); after that, IntelliSenseServer.Refresh() re-reads it. All the Excel
    // instances of a user share the one file: a function registered in another Excel loses
    // its full help in this one when this one next writes the file, and shows the shortened
    // descriptions instead.
    internal static class IntelliSenseFile
    {
        private const string Namespace = "http://schemas.excel-dna.net/intellisense/1.0";

        // What this Excel last wrote, so that an unchanged list doesn't refresh IntelliSense.
        private static string lastWritten;

        private static string FilePath => Path.ChangeExtension(ExcelDnaUtil.XllPath, ".intellisense.xml");

        internal class Function
        {
            internal string Name, Description, HelpTopic;
            internal string[] ArgumentNames, ArgumentDescriptions;
        }

        private static List<Function> ownFunctions;

        // Writes the file listing the add-in's own functions and these exposed ones, if that
        // differs from what this Excel last wrote. Returns whether it wrote, for the caller to
        // refresh IntelliSense. Failure to write (the add-in in a read-only folder, say) only
        // loses the full-length help.
        internal static bool Write(IList<Function> exposed, out string error)
        {
            error = null;
            if (ownFunctions == null) ownFunctions = OwnFunctions();
            var functions = new List<Function>(ownFunctions);
            functions.AddRange(exposed);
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
                    // Replaces the registered one, so the function name in the tooltip still
                    // links to its help.
                    if (!string.IsNullOrEmpty(f.HelpTopic)) w.WriteAttributeString("HelpTopic", f.HelpTopic);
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

        // The add-in's visible worksheet functions, named as registered (from their attributes),
        // described as in the documentation where it describes them, else as registered.
        private static List<Function> OwnFunctions()
        {
            Dictionary<string, DocumentedFunction> docs;
            try { docs = ReadDocumentation(); }
            catch (Exception) { docs = new Dictionary<string, DocumentedFunction>(); }

            var result = new List<Function>();
            foreach (Type type in typeof(IntelliSenseFile).Assembly.GetTypes())
            {
                foreach (MethodInfo m in type.GetMethods(BindingFlags.Public | BindingFlags.Static))
                {
                    var fa = m.GetCustomAttribute<ExcelFunctionAttribute>();
                    if (fa == null || fa.IsHidden) continue;
                    var f = new Function
                    {
                        Name = fa.Name ?? m.Name,
                        Description = fa.Description ?? "",
                        HelpTopic = fa.HelpTopic,
                    };
                    docs.TryGetValue(f.Name, out DocumentedFunction d);
                    if (d != null && d.Description != "") f.Description = d.Description;
                    var names = new List<string>();
                    var descriptions = new List<string>();
                    foreach (ParameterInfo p in m.GetParameters())
                    {
                        var aa = p.GetCustomAttribute<ExcelArgumentAttribute>();
                        string name = aa?.Name ?? p.Name;
                        string description = aa?.Description ?? "";
                        if (d != null && d.Arguments.TryGetValue(name, out string documented)) description = documented;
                        if (p.GetCustomAttribute<ParamArrayAttribute>() != null)
                        {
                            // As Excel-DNA registers params arguments (ParamsRegistration): Args1,
                            // then "...", both with the description.
                            names.Add(name + "1"); descriptions.Add(description);
                            names.Add("..."); descriptions.Add(description);
                        }
                        else
                        {
                            names.Add(name); descriptions.Add(description);
                        }
                    }
                    f.ArgumentNames = names.ToArray();
                    f.ArgumentDescriptions = descriptions.ToArray();
                    result.Add(f);
                }
            }
            result.Sort((a, b) => string.CompareOrdinal(a.Name, b.Name));
            return result;
        }

        private class DocumentedFunction
        {
            internal string Description = "";
            internal readonly Dictionary<string, string> Arguments = new Dictionary<string, string>();
        }

        // docs/src/functions.md: for each "## [`Name`](@id ...)" section, the paragraphs before
        // the signature (a fenced block) describe the function, and the rows of its
        // |Argument|Description| table its arguments ("Args..." describes Args).
        private static Dictionary<string, DocumentedFunction> ReadDocumentation()
        {
            string text;
            using (Stream s = typeof(IntelliSenseFile).Assembly.GetManifestResourceStream("functions.md"))
            using (var r = new StreamReader(s, Encoding.UTF8))
            {
                text = r.ReadToEnd();
            }
            var result = new Dictionary<string, DocumentedFunction>(StringComparer.OrdinalIgnoreCase);
            DocumentedFunction current = null;
            bool inDescription = false;
            var description = new List<string>();
            foreach (string raw in text.Replace("\r", "").Split('\n'))
            {
                string line = raw.TrimEnd();
                Match heading = Regex.Match(line, @"^##\s+\[`([^`]+)`\]");
                if (heading.Success)
                {
                    current = new DocumentedFunction();
                    result[heading.Groups[1].Value] = current;
                    inDescription = true;
                    description.Clear();
                    continue;
                }
                if (current == null) continue;
                if (inDescription)
                {
                    if (line.StartsWith("```", StringComparison.Ordinal))
                    {
                        current.Description = Paragraphs(description);
                        inDescription = false;
                    }
                    else description.Add(line);
                    continue;
                }
                // A table row other than the header and the |:---| line under it.
                if (line.StartsWith("|", StringComparison.Ordinal) && line.EndsWith("|", StringComparison.Ordinal)
                    && !line.StartsWith("|Argument|", StringComparison.Ordinal) && !line.StartsWith("|:", StringComparison.Ordinal))
                {
                    string row = line.Substring(1, line.Length - 2);
                    int bar = row.IndexOf('|');
                    if (bar < 0) continue;
                    string name = Plain(row.Substring(0, bar)).TrimEnd('.');
                    current.Arguments[name] = Plain(row.Substring(bar + 1));
                }
            }
            return result;
        }

        // Lines of Markdown as plain text: blank lines separate paragraphs, and other line
        // breaks are spaces.
        private static string Paragraphs(List<string> lines)
        {
            var paragraphs = new List<string>();
            var current = new List<string>();
            foreach (string l in lines)
            {
                if (l.Trim() == "")
                {
                    if (current.Count > 0) paragraphs.Add(Plain(string.Join(" ", current)));
                    current.Clear();
                }
                else current.Add(l.Trim());
            }
            if (current.Count > 0) paragraphs.Add(Plain(string.Join(" ", current)));
            return string.Join("\n\n", paragraphs);
        }

        // Markdown to plain text, as for docstrings (_plain in src/expose.jl): links keep their
        // text, code and bold lose their marks.
        private static string Plain(string s)
        {
            s = Regex.Replace(s, @"\[([^\]]*)\]\([^)]*\)", "$1");
            s = s.Replace("`", "").Replace("**", "");
            return Regex.Replace(s, @"\s+", " ").Trim();
        }
    }
}
