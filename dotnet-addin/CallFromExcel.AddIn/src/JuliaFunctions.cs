using System;
using System.Text;
using ExcelDna.Integration;

namespace CallFromExcel.AddIn
{
    // C# port of the worksheet-facing functions (modMain.bas) as Excel-DNA XLL functions.
    // JuliaCallVBA/JuliaEvalVBA, which can return dictionaries and nested arrays, are in
    // ComServer.cs; JuliaCallHandle and JuliaHandleInfo in JuliaHandles.cs; and functions
    // exposed from Julia are registered at run time by NamedFunctions.cs.
    //
    // None is registered thread-safe, so Excel runs them one at a time on its main thread, as
    // it did JuliaExcel's VBA functions. Julia functions can have side effects, and the Julia
    // server keeps each call's arguments in globals (args_from_xl etc.), so concurrent calls
    // could see each other's arguments.
    public static class JuliaFunctions
    {
        // Excel 2016 and later. (Excel 2013 and earlier, which CallFromExcel doesn't support,
        // capped strings in an array at 255 characters.)
        private const int StringLengthLimit = 32768;

        // The documentation site (docs/ in the repository), for the ribbon's Help button, the
        // About dialog and error messages.
        internal const string DocsUrl = "https://pgs62.github.io/CallFromExcel.jl/stable/";

        // Each function's HelpTopic is its section of the documentation's Worksheet functions
        // page, whose anchors are the function's name in lower case. Excel opens it from "Help
        // on this function" in the Insert Function dialog, and IntelliSense makes the
        // function's name in its pop-up a link to it. (Add-ins up to 0.1.8 link to the README's
        // anchors instead, https://github.com/PGS62/CallFromExcel.jl#juliacall etc., which the
        // README keeps.)
        internal const string HelpRoot = DocsUrl + "functions/#";

        // Parameter order (UseLinux, MinimiseWindow, CommandLineOptions, Packages,
        // BashStatements, TimeOut) deliberately matches the old VBA worksheet function
        // (modMain.bas) exactly - dropping any of them from the signature (as an earlier
        // version of this wrapper did, before WSL support existed here) broke every old
        // formula that set a later positional argument (e.g.
        // "=JuliaLaunch(,,""--project=...."")" to set CommandLineOptions) by silently
        // shifting it onto the wrong parameter.
        [ExcelFunction(Description = "Launches a local Julia session which listens to the current Excel session and responds to calls to JuliaEval etc. Uses only its own arguments, not the ribbon's Launch Settings.", HelpTopic = HelpRoot + "julialaunch", IsThreadSafe = false)]
        public static object JuliaLaunch(
            [ExcelArgument(Name = "UseLinux", Description = "Launch Julia under WSL instead of natively on Windows.")] object useLinux,
            [ExcelArgument(Name = "MinimiseWindow", Description = "Launch Julia's console window minimised.")] object minimiseWindow,
            [ExcelArgument(Name = "CommandLineOptions", Description = "Command line options for Julia, e.g. --project=C:\\MyProject or --banner=no. A --project folder must exist; --project=@temp gives a temporary environment (Julia 1.11 or later).")] object commandLineOptions,
            [ExcelArgument(Name = "Packages", Description = "Packages to load, comma-delimited, which must be installed in Julia's active environment (the --project one, or the default). With --project=@temp, any missing are installed first, then loaded like the others.")] object packages,
            [ExcelArgument(Name = "BashStatements", Description = "Relevant only when UseLinux is TRUE. Bash statements to run before launching Julia under WSL, e.g. to set environment variables. Delimit multiple statements with the line feed character.")] object bashStatements,
            [ExcelArgument(Name = "TimeOut", Description = "Seconds to wait for Julia to fully start before giving up waiting. Defaults to 30.")] object timeOut)
        {
            if (ExcelDnaUtil.IsInFunctionWizard()) return FunctionWizardMessage;
            object[] all = { useLinux, minimiseWindow, commandLineOptions, packages, bashStatements, timeOut };
            foreach (object arg in all)
            {
                if (arg is ExcelError) return arg;
            }
            try
            {
                // A blank cell (ExcelEmpty) means the same as an omitted argument (ExcelMissing).
                bool linux = IsOmitted(useLinux) ? false : Convert.ToBoolean(useLinux);
                string bash = IsOmitted(bashStatements) ? "" : Convert.ToString(bashStatements);
                bool minimise = IsOmitted(minimiseWindow) ? false : Convert.ToBoolean(minimiseWindow);
                string cmdOpts = IsOmitted(commandLineOptions) ? "" : Convert.ToString(commandLineOptions);
                string pkgs = IsOmitted(packages) ? "" : Convert.ToString(packages);
                int timeout = IsOmitted(timeOut) ? 30 : Convert.ToInt32(Convert.ToDouble(timeOut));
                string message = CallFromExcel.AddIn.JuliaLaunch.Launch(useLinux: linux, minimiseWindow: minimise, commandLineOptions: cmdOpts, packages: pkgs, bashStatements: bash, timeoutSeconds: timeout);
                AfterLaunch();
                return message;
            }
            catch (Exception ex)
            {
                return ErrorText(ex.Message);
            }
        }

        // What follows a launch, from the JuliaLaunch worksheet function, the ribbon's Launch
        // Julia button and VBA's jl.JuliaLaunch: rebuild handles if Julia is a new session, and
        // register any functions it has exposed.
        internal static void AfterLaunch()
        {
            JuliaHandles.AfterLaunch();
            NamedFunctions.AfterJuliaChange();
        }

        // The COM server runs these with Application.Run (see AddInCommands), as it runs in a
        // separate copy of this assembly and can't call AfterLaunch or AfterJuliaChange itself.
        // AfterChange is not AfterJuliaReply: the reply was to the COM server, whose copy of
        // JuliaHttpClient has it, and which has already checked its exposed version.
        [ExcelCommand(Name = AddInCommands.AfterLaunch)]
        public static void AfterLaunchCommand()
        {
            AfterLaunch();
        }

        [ExcelCommand(Name = AddInCommands.AfterChange)]
        public static void AfterChangeCommand()
        {
            NamedFunctions.AfterJuliaChange();
        }

        [ExcelFunction(Description = "Call a named Julia function, passing in data from the worksheet. Returns an error string for results that cannot be displayed on a worksheet (nested arrays, dictionaries etc).", HelpTopic = HelpRoot + "juliacall", IsThreadSafe = false)]
        public static object JuliaCall(
            [ExcelArgument(Name = "JuliaFunction", Description = "The name of a Julia function visible from the Julia REPL.")] string juliaFunction,
            [ExcelArgument(Name = "Args", Description = "Zero or more arguments: a number, string, Boolean, empty cell, or array/range.")] params object[] args)
        {
            return CallCore(juliaFunction, args, "/call");
        }

        [ExcelFunction(Description = "Call a named Julia function, passing positional and named arguments from the worksheet. The argument \";\" marks where the named arguments start, given as name-value pairs. A named argument whose value is \";\" must be the last pair.", HelpTopic = HelpRoot + "juliacallnamedargs", IsThreadSafe = false)]
        public static object JuliaCallNamedArgs(
            [ExcelArgument(Name = "JuliaFunction", Description = "The name of a Julia function visible from the Julia REPL.")] string juliaFunction,
            [ExcelArgument(Name = "Args", Description = "Positional arguments, then \";\", then name/value pairs for keyword arguments.")] params object[] args)
        {
            return CallCore(juliaFunction, args, "/callkw");
        }

        // Volatile, as is JuliaExcelPID below: neither has arguments, so otherwise Excel would
        // never recalculate them - JuliaIsRunning would keep its value from before JuliaLaunch,
        // and a saved JuliaExcelPID would show a previous Excel session's process id.
        [ExcelFunction(Description = "Returns TRUE if a Julia session is running and listening to this Excel session.", HelpTopic = HelpRoot + "juliaisrunning", IsThreadSafe = false, IsVolatile = true)]
        public static bool JuliaIsRunning()
        {
            // Improves on the VBA original's approach (matching a console window titled
            // "serving Excel PID <n>"): this project's own investigation found that
            // window-title matching failed when Julia ran in Windows Terminal, and can still
            // fail for a session attached with serve_xl, so this checks the thing
            // that actually matters -- is something listening on the cached port -- same
            // signal JuliaLaunch itself already relies on.
            int port = JuliaPort.GetJuliaPortOrZero();
            return port != 0 && JuliaHttpClient.IsListening(port);
        }

        [ExcelFunction(Description = "Returns the process id of the current Excel session. Only needed if more than one Excel instance is running - pass it to serve_xl(pid) to say which one to attach to.", HelpTopic = HelpRoot + "juliaexcelpid", IsThreadSafe = false, IsVolatile = true)]
        public static int JuliaExcelPID()
        {
            return System.Diagnostics.Process.GetCurrentProcess().Id;
        }

        [ExcelFunction(Description = "Set a global variable in the Julia process.", HelpTopic = HelpRoot + "juliasetvar", IsThreadSafe = false)]
        public static object JuliaSetVar(
            [ExcelArgument(Name = "VariableName", Description = "The name of the variable to be set. Must follow Julia's rules for allowed variable names.")] string variableName,
            [ExcelArgument(Name = "RefersTo", Description = "An Excel range, or a number, string, Boolean, empty cell or array of such types.")] object refersTo)
        {
            return CallCore("CallFromExcel.setvar", new[] { (object)variableName, refersTo }, "/call");
        }

        [ExcelFunction(Description = "Load a Julia source file into the Julia process, to make additional functions available via JuliaEval and JuliaCall.", HelpTopic = HelpRoot + "juliainclude", IsThreadSafe = false)]
        public static object JuliaInclude(
            [ExcelArgument(Name = "FileName", Description = "The full name of the file to be included.")] string fileName)
        {
            object result = CallCore("include", new object[] { fileName.Replace("\\", "/") }, "/call");
            NamedFunctions.AfterJuliaReply();
            return result;
        }

        // Excel evaluates functions on every edit in the Insert Function (fx) dialog, to show
        // "Formula result =". These functions can have side effects (launching Julia, setting
        // variables, running partly-typed code), so they do nothing there - as in JuliaExcel.
        private const string FunctionWizardMessage = "#Disabled in Function Wizard!";

        // A failure as a worksheet function returns it: "#<message>!", whatever the message
        // already starts or ends with (some exception messages start with "#" or end with "."),
        // so that "#...!" reliably tells a failure apart from Excel's own error text, such as
        // "#N/A". Every failure string from a worksheet function is made here or written in
        // that form.
        internal static string ErrorText(string message)
        {
            string m = (message ?? "").Trim().TrimStart('#').TrimEnd('.', '!', ' ');
            return "#" + m + "!";
        }

        private static bool IsOmitted(object arg)
        {
            return arg is ExcelMissing || arg is ExcelEmpty;
        }

        internal static object CallCore(string juliaFunction, object[] args, string endpoint)
        {
            if (ExcelDnaUtil.IsInFunctionWizard()) return FunctionWizardMessage;
            try
            {
                if (JuliaPort.GetJuliaPortOrZero() == 0)
                {
                    return "#Please call JuliaLaunch before calling JuliaEval or JuliaCall!";
                }

                if (WireFormatBinary.UseForJuliaCall && (endpoint == "/call" || endpoint == "/callkw"))
                {
                    return DecodeForWorksheet(JuliaHttpClient.PostBytes(BuildBinaryCall(juliaFunction, args), JuliaHttpClient.BinaryContentType, endpoint));
                }
                string payload = BuildCallPayload(juliaFunction, args);
                string responseWire = JuliaHttpClient.Post(payload, endpoint);
                return DecodeForWorksheet(responseWire);
            }
            catch (Exception ex)
            {
                return ErrorText(ex.Message);
            }
        }

        // Used by JuliaHandles to create, count and free handles, and by NamedFunctions.
        internal static object CallForHandles(string juliaFunction, object[] args, bool mapHandles = true)
        {
            if (JuliaPort.GetJuliaPortOrZero() == 0)
            {
                return "#Please call JuliaLaunch before calling JuliaCallHandle or JuliaEval!";
            }
            return DecodeForWorksheet(JuliaHttpClient.Post(BuildCallPayload(juliaFunction, args, mapHandles), "/call"));
        }

        // One pass over the result: Julia's Excel errors become worksheet errors, and
        // nothing/missing an empty cell.
        internal static object DecodeForWorksheet(string responseWire)
        {
            string failure = WireFormatDecode.FailureMessage(responseWire);
            if (failure != null) return ErrorText(failure);
            object result = WireFormatDecode.Decode(responseWire, allowNesting: false, stringLengthLimit: StringLengthLimit, vectorToColumn: true, forWorksheet: true);
            return WireFormatDecode.MapLeaves(result, v => v is ExcelErrorValue ev ? MapToExcelDnaError(ev.Code) : v ?? ExcelEmpty.Value);
        }

        [ExcelFunction(Description = "Evaluate a Julia expression and return the result to an Excel worksheet, or with ReturnHandle TRUE, a handle to the result.", HelpTopic = HelpRoot + "juliaeval", IsThreadSafe = false)]
        public static object JuliaEval(
            [ExcelArgument(Name = "JuliaExpression", Description = "Any valid Julia code, as a string. Can also be a one-column range to evaluate multiple Julia statements.")] object juliaExpression,
            [ExcelArgument(Name = "ReturnHandle", Description = "Optional, default FALSE. TRUE returns a handle to the result, which stays in Julia while a formula uses it. The code is evaluated again only when it changes.")] object returnHandle)
        {
            if (ExcelDnaUtil.IsInFunctionWizard()) return FunctionWizardMessage;
            if (juliaExpression is ExcelError) return juliaExpression;
            if (returnHandle is ExcelError) return returnHandle;
            // As Excel's own logical arguments: TRUE/FALSE or a number (non-zero is TRUE).
            bool wantHandle;
            if (IsOmitted(returnHandle)) wantHandle = false;
            else if (returnHandle is bool b) wantHandle = b;
            else if (returnHandle is double d) wantHandle = d != 0;
            else return "#ReturnHandle must be TRUE or FALSE!";
            try
            {
                // Before the JuliaLaunch check: a handle's topic retries a failed create on the
                // next recalculation, and reports "call JuliaLaunch" itself.
                if (wantHandle)
                {
                    // The check is queued, so it runs after the handle's code has been
                    // evaluated, in case that code exposed functions.
                    NamedFunctions.AfterJuliaChange();
                    return JuliaHandles.EvalHandle(ConcatenateExpressions(juliaExpression));
                }

                if (JuliaPort.GetJuliaPortOrZero() == 0)
                {
                    return "#Please call JuliaLaunch before calling JuliaEval or JuliaCall!";
                }

                string expression = ConcatenateExpressions(juliaExpression);
                string responseWire = JuliaHttpClient.Post(expression, "/eval");
                NamedFunctions.AfterJuliaReply();
                return DecodeForWorksheet(responseWire);
            }
            catch (Exception ex)
            {
                return ErrorText(ex.Message);
            }
        }

        // Port of JuliaCall's own argument-encoding loop (modMain.bas): wraps the function
        // name and each argument as elements of the general "*1,<n>;..." wire envelope.
        // No separate Range->.Value2 step is needed here (unlike JuliaCallVBA's VBA
        // original): a worksheet-called XLL function with `object`/`object[]` parameters
        // already receives resolved values, not a live Range reference, from Excel's own
        // calling convention -- confirmed for the VBA original earlier in this project's
        // own investigation (a Variant-typed UDF parameter never receives a Range object
        // when called from a worksheet formula).
        //
        // mapHandles false sends string arguments as they are, even if they look like object
        // handles: for code to evaluate, which must reach Julia as text.
        // The binary-format counterpart of DecodeForWorksheet(string) - PROTOTYPE. A binary reply
        // is decoded straight to Excel-DNA's values; a text one (scalars, failures, anything Julia
        // sent as text) as before.
        internal static object DecodeForWorksheet(JuliaHttpClient.JuliaReply reply)
        {
            if (reply.Binary == null) return DecodeForWorksheet(reply.Text);
            return WireFormatBinary.Decode(reply.Binary, StringLengthLimit, MapToExcelDnaError, ExcelEmpty.Value);
        }

        // The binary-format counterpart of BuildCallPayload - PROTOTYPE: a call container whose
        // parts are the function name and each argument, a range as a binary array and anything
        // else (or a range holding an object handle) in the text format.
        internal static byte[] BuildBinaryCall(string juliaFunction, object[] args)
        {
            var parts = new byte[1 + args.Length][];
            var isBinary = new bool[parts.Length];
            parts[0] = Encoding.UTF8.GetBytes(WireFormatEncode.Encode(juliaFunction));
            for (int i = 0; i < args.Length; i++)
            {
                if (args[i] is object[,] range)
                {
                    try
                    {
                        parts[i + 1] = WireFormatBinary.Encode(range, checkHandles: true);
                        isBinary[i + 1] = true;
                        continue;
                    }
                    catch (WireFormatBinary.HandleInRangeException) { }
                }
                parts[i + 1] = Encoding.UTF8.GetBytes(WireFormatEncode.Encode(FromExcelDna(args[i])));
            }
            return WireFormatBinary.BuildCall(parts, isBinary);
        }

        internal static string BuildCallPayload(string juliaFunction, object[] args, bool mapHandles = true)
        {
            string fnEncoded = WireFormatEncode.Encode(juliaFunction);
            var encoded = new string[1 + args.Length];
            encoded[0] = fnEncoded;
            for (int i = 0; i < args.Length; i++)
            {
                encoded[i + 1] = WireFormatEncode.Encode(!mapHandles && args[i] is string ? args[i] : FromExcelDna(args[i]));
            }

            var lens = new StringBuilder();
            foreach (string e in encoded) { lens.Append(e.Length); lens.Append(','); }

            return "*1," + encoded.Length + ";" + lens + ";" + string.Concat(encoded);
        }

        // Converts Excel-DNA's own argument types to the ones WireFormatEncode knows:
        // blank cells and omitted arguments (ExcelEmpty/ExcelMissing) to null, and error
        // values (the ExcelError enum, e.g. #DIV/0!) to ExcelErrorValue. WireFormatEncode
        // can't do this itself, since it must not reference ExcelDna.Integration (see
        // ComServer.CallCore). Excel-DNA passes a range as a zero-based object[,] (or
        // object[]) of scalars, converted here in place.
        private static object FromExcelDna(object value)
        {
            if (value is object[,] matrix)
            {
                int nr = matrix.GetLength(0), nc = matrix.GetLength(1);
                for (int i = 0; i < nr; i++)
                    for (int j = 0; j < nc; j++)
                        matrix[i, j] = FromExcelDnaScalar(matrix[i, j]);
                return matrix;
            }
            if (value is object[] vector)
            {
                for (int i = 0; i < vector.Length; i++) vector[i] = FromExcelDnaScalar(vector[i]);
                return vector;
            }
            return FromExcelDnaScalar(value);
        }

        private static object FromExcelDnaScalar(object value)
        {
            if (value is ExcelEmpty || value is ExcelMissing) return null;
            if (value is ExcelError error) return new ExcelErrorValue(2000 + (int)error);
            // A handle is sent as a reference to its Julia object.
            if (value is string s && HandlePattern.TryGetKey(s, out string key)) return new JuliaHandleRef(key);
            return value;
        }

        // Maps a wire-format error code (VBA's own XlCVError UI numbering, e.g. 2042 for
        // #N/A) to Excel-DNA's ExcelError enum, which Excel-DNA recognises and converts to a
        // genuine XLOPER error in a worksheet cell. VBA's numbering is exactly 2000 + the
        // underlying xlerror code Excel-DNA itself uses (confirmed empirically: 2007-2000=7=
        // ExcelErrorDiv0's own value, etc.), but this Excel-DNA version (1.9.0) only defines
        // enum members for the 8 "classic" errors - the 6 newer dynamic-array-era codes
        // (#SPILL!, #CALC!, #BLOCKED!, #CONNECT!, #FIELD!, #UNKNOWN!, codes 2045-2050) have
        // no native XLOPER error representation here, so they fall back to a text
        // approximation rather than losing the value entirely.
        private static object MapToExcelDnaError(int code)
        {
            switch (code)
            {
                case 2000: return ExcelError.ExcelErrorNull;
                case 2007: return ExcelError.ExcelErrorDiv0;
                case 2015: return ExcelError.ExcelErrorValue;
                case 2023: return ExcelError.ExcelErrorRef;
                case 2029: return ExcelError.ExcelErrorName;
                case 2036: return ExcelError.ExcelErrorNum;
                case 2042: return ExcelError.ExcelErrorNA;
                case 2043: return ExcelError.ExcelErrorGettingData;
                default: return "#ERR" + code + "!";
            }
        }

        // Port of ConcatenateExpressions (modPrivateMethods.bas). Uses Array.GetLowerBound/
        // GetValue rather than casting to object[]/object[,] directly - see ComServer.cs's
        // own copy of this method for why a direct cast isn't safe in general (a non-zero-
        // lower-bound 1-D array isn't an object[] at all).
        private static string ConcatenateExpressions(object juliaExpression)
        {
            var arr = juliaExpression as Array;
            if (arr != null)
            {
                if (arr.Rank == 1)
                {
                    int lb = arr.GetLowerBound(0);
                    int ub = arr.GetUpperBound(0);
                    var parts = new string[ub - lb + 1];
                    for (int i = lb; i <= ub; i++) parts[i - lb] = ExpressionLine(arr.GetValue(i));
                    return string.Join("\n", parts);
                }
                if (arr.Rank == 2)
                {
                    int lb0 = arr.GetLowerBound(0);
                    int ub0 = arr.GetUpperBound(0);
                    int lb1 = arr.GetLowerBound(1);
                    int nc = arr.GetUpperBound(1) - lb1 + 1;
                    if (nc > 1) throw new ArgumentException("When passed as an array or a Range, JuliaExpression should have only one column, but got " + nc + " columns");
                    var parts = new string[ub0 - lb0 + 1];
                    for (int i = lb0; i <= ub0; i++) parts[i - lb0] = ExpressionLine(arr.GetValue(i, lb1));
                    return string.Join("\n", parts);
                }
                throw new ArgumentException("Too many dimensions");
            }
            return ExpressionLine(juliaExpression);
        }

        // A blank cell in a range of expressions is a blank line, not the text of
        // ExcelEmpty's type name.
        private static string ExpressionLine(object cell)
        {
            return cell is ExcelEmpty ? "" : Convert.ToString(cell);
        }
    }
}
