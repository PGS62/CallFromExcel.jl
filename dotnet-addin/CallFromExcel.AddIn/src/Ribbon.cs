using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;

namespace CallFromExcel.AddIn
{
    // The "Julia" ribbon tab. Excel-DNA finds this class because it derives from ExcelRibbon,
    // and loads it through a COM add-in it creates at load time; ComVisible(true) is needed
    // since the assembly as a whole is ComVisible(false) (AssemblyInfo.cs). Ribbon callbacks
    // run on Excel's main thread, as the worksheet functions do.
    [ComVisible(true)]
    public class Ribbon : ExcelRibbon
    {
        // The title of our message boxes and dialogs - the package name, as on the ribbon.
        internal const string DialogTitle = "CallFromExcel.jl";

        public override string GetCustomUI(string RibbonID)
        {
            return @"<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui' onLoad='OnRibbonLoad' loadImage='LoadImage'>
  <ribbon>
    <tabs>
      <tab id='CallFromExcelTab' label='Julia'>
        <group id='CallFromExcelGroup' label='CallFromExcel.jl'>
          <button id='LaunchJulia' label='Launch Julia' image='JuliaLogo' size='large'
                  onAction='OnLaunchJulia'
                  screentip='Launch Julia'
                  supertip='Launch a local Julia session for this Excel session, using the Launch Settings.' />
          <button id='LaunchSettings' label='Launch Settings...' imageMso='AddInManager' size='large'
                  onAction='OnLaunchSettings'
                  supertip='Choose the project folder, packages and other options the Launch Julia button uses. JuliaLaunch() formulas use their own arguments instead.' />
          <button id='ShowJuliaWindow' label='Show Julia' imageMso='WindowUnhide'
                  onAction='OnShowJuliaWindow'
                  supertip='Bring the Julia window serving this Excel session to the front, restoring it if it is minimised.' />
          <button id='CloseJulia' label='Close Julia' imageMso='PrintPreviewClose'
                  onAction='OnCloseJulia'
                  supertip='Close the Julia session serving this Excel session, after asking for confirmation. Variables and functions defined in it are lost.' />
          <checkBox id='DisplayResults' label='Display Results'
                    getPressed='GetDisplayResultsPressed' onAction='OnDisplayResults'
                        supertip='Show each call from Excel, and the result returned, in the Julia window - as display_results(true) does in Julia. Ticked when it is on in the running Julia session.' />
          <box id='IncludeFileRow' boxStyle='horizontal'>
            <comboBox id='IncludeFileBox' label='File:' sizeString='C:\Users\username\Documents\Projects\Example\src\example.jl'
                      getText='GetIncludeText' onChange='OnIncludeTextChanged'
                      getItemCount='GetRecentCount' getItemLabel='GetRecentLabel'
                      screentip='Julia file'
                      getSupertip='GetIncludeSupertip' />
            <button id='BrowseIncludeFile' label='Browse...' showLabel='false' imageMso='FileOpen'
                    onAction='OnBrowseIncludeFile'
                    screentip='Browse'
                    supertip='Choose a Julia file to put in the box. It is not included until you click Include.' />
          </box>
          <button id='IncludeFile' label='Include' imageMso='CodeEdit' getEnabled='GetIncludeEnabled'
                  onAction='OnIncludeFile'
                  supertip='Load the file in the box into Julia, as JuliaInclude does, making the functions it defines available to JuliaCall and JuliaEval. Does not trigger recalculation.' />
          <button id='RegisterFunctions' label='Register Functions' imageMso='FunctionWizard'
                  onAction='OnRegisterFunctions'
                  supertip='Make the Julia functions marked with @excel or expose_to_excel callable as worksheet functions. This happens automatically after JuliaLaunch, JuliaInclude and JuliaEval; use this button for functions exposed from the Julia REPL or from VBA.' />
          <splitButton id='RebuildObjects'>
            <button id='RebuildObjectsMain' label='Rebuild Objects' imageMso='RefreshAll'
                    onAction='OnRebuildObjects'
                    screentip='Rebuild Objects'
                    supertip='Rebuild the Julia object of every handle on the worksheets, as after changing the Julia code that builds them. Cells using handles are then recalculated; other cells are not. The arrow offers to recalculate every formula too.' />
            <menu id='RebuildObjectsMenu' itemSize='large'>
              <button id='RebuildObjectsOnly' label='Rebuild Objects' imageMso='RefreshAll'
                      onAction='OnRebuildObjects'
                      description='Rebuild the Julia object of every handle on the worksheets. Cells using handles are recalculated; other cells are not.' />
              <button id='RebuildObjectsRecalculateAll' label='Rebuild Objects and Recalculate All' imageMso='CalculateNow'
                      onAction='OnRebuildObjectsRecalculateAll'
                      description='Also recalculate every formula in every open workbook, as Ctrl+Alt+F9 does - so JuliaCall and other formulas use changed Julia code too. Can be slow.' />
            </menu>
          </splitButton>
          <button id='CallFromExcelHelp' label='Help' size='large' imageMso='Help'
                  onAction='OnHelp'
                  supertip='Open the CallFromExcel.jl documentation in your browser.' />
          <button id='CallFromExcelAbout' label='About' size='large' imageMso='Info'
                  onAction='OnAbout'
                  supertip='Show the version of the CallFromExcel add-in, and of the CallFromExcel package and Julia in the Julia session it is connected to.' />
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";
        }

        // Images named with image='...' in the XML. Excel-DNA accepts a Bitmap, or the name of a
        // built-in Office icon, used here when no julia.exe with an icon is found. 128 pixels, so
        // the logo stays sharp when Office scales it for a high-DPI display.
        public override object LoadImage(string imageId)
        {
            if (imageId == "JuliaLogo") return (object)JuliaIcon.Bitmap(128) ?? "MacroPlay";
            return null;
        }

        public void OnLaunchJulia(IRibbonControl control)
        {
            Launch(LaunchSettings.Load());
        }

        public void OnLaunchSettings(IRibbonControl control)
        {
            try
            {
                using (var form = new LaunchSettingsForm(LaunchSettings.Load()))
                {
                    if (form.ShowDialog(new ExcelWindow()) == DialogResult.Yes) Launch(form.Settings);
                }
            }
            catch (Exception ex)
            {
                ShowError(ex);
            }
        }

        public void OnShowJuliaWindow(IRibbonControl control)
        {
            string title = JuliaLaunch.JuliaWindowTitle(System.Diagnostics.Process.GetCurrentProcess().Id);
            if (WindowUtils.TryGetHandleFromPartialCaption(title, out IntPtr hwnd))
            {
                WindowUtils.ShowAndActivate(hwnd);
                return;
            }
            // Running but not found by its title: e.g. a session attached with serve_xl, whose
            // window (VS Code's terminal, say) isn't titled by CallFromExcel.
            string message = JuliaFunctions.JuliaIsRunning()
                ? "Julia is running, but its window couldn't be found. If you attached your own Julia session with serve_xl, switch to it directly."
                : "Julia isn't running. Use Launch Julia to start it.";
            MessageBox.Show(new ExcelWindow(), message, DialogTitle, MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        // Kept so the Julia File box can be refreshed (InvalidateControl) after Browse or Include.
        // Static so the static Launch can refresh the Display Results toggle after a launch.
        private static IRibbonUI _ribbon;

        public void OnRibbonLoad(IRibbonUI ribbon)
        {
            _ribbon = ribbon;
        }

        // The Julia File box: its text is the file to include, its drop-down the recent files.
        public string GetIncludeText(IRibbonControl control) => IncludeFiles.Current;

        // Three drop-down items that act rather than name a file: "(No file)" first, when the box
        // has a file, to empty it - deleting all the text doesn't, since Office then puts the old
        // text back without telling the add-in - then after the recent files "Browse...", as the
        // button beside the box does, and "Clear history", when there is history to clear. A
        // ribbon combo box's items can only be text (no separator line, no action of their own),
        // so choosing one arrives here as the box's text changing to its label, which no file
        // path can equal.
        private const string NoFileLabel = "(No file)";
        private const string BrowseLabel = "Browse...";
        private const string ClearHistoryLabel = "Clear history";

        public void OnIncludeTextChanged(IRibbonControl control, string text)
        {
            if (text == ClearHistoryLabel) IncludeFiles.ClearRecent();   // and keep the current file
            else if (text == NoFileLabel) IncludeFiles.Current = "";
            else if (text == BrowseLabel) BrowseForIncludeFile();
            else if (KeepMissingRecentFile(IncludeFiles.Clean(text))) IncludeFiles.Choose(text);
            RefreshFileControls();
        }

        // A recent file chosen from the list that no longer exists (moved, deleted, or on a drive
        // not connected now): offers to remove it from the list. Returns whether to choose it
        // anyway - true unless it is removed. A typed path that doesn't exist isn't asked about:
        // it's just not added to the list (see IncludeFiles.Choose).
        private static bool KeepMissingRecentFile(string path)
        {
            if (path == "" || File.Exists(path) || !IncludeFiles.IsRecent(path)) return true;
            DialogResult answer = MessageBox.Show(new ExcelWindow(),
                "File not found:\n" + path + "\n\nRemove it from the list of recent files?",
                DialogTitle, MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (answer != DialogResult.Yes) return true;
            IncludeFiles.RemoveRecent(path);
            if (string.Equals(IncludeFiles.Current, path, StringComparison.OrdinalIgnoreCase)) IncludeFiles.Current = "";
            return false;
        }

        // The box (to show the cleaned path, e.g. without quotes) and Include (enabled or not).
        private static void RefreshFileControls()
        {
            _ribbon?.InvalidateControl("IncludeFileBox");
            _ribbon?.InvalidateControl("IncludeFile");
        }

        // Include is greyed out while the box is empty.
        public bool GetIncludeEnabled(IRibbonControl control) => IncludeFiles.Current != "";

        private static List<string> DropDownItems()
        {
            var items = new List<string>();
            if (IncludeFiles.Current != "") items.Add(NoFileLabel);
            List<string> recent = IncludeFiles.Recent;
            items.AddRange(recent);
            items.Add(BrowseLabel);
            if (recent.Count > 0) items.Add(ClearHistoryLabel);
            return items;
        }

        public int GetRecentCount(IRibbonControl control) => DropDownItems().Count;

        public string GetRecentLabel(IRibbonControl control, int index)
        {
            List<string> items = DropDownItems();
            return index < items.Count ? items[index] : "";
        }

        // The full path on hovering, since a long one doesn't fit in the box.
        public string GetIncludeSupertip(IRibbonControl control)
        {
            string current = IncludeFiles.Current;
            return (current == "" ? "No file chosen." : current) +
                "\n\nType or paste a path, choose a recent file from the list, or use Browse. Then click Include.";
        }

        public void OnBrowseIncludeFile(IRibbonControl control)
        {
            BrowseForIncludeFile();
            RefreshFileControls();
        }

        private static void BrowseForIncludeFile()
        {
            string current = IncludeFiles.Current;
            using (var dialog = new OpenFileDialog
            {
                Title = "Choose Julia File",
                Filter = "Julia files (*.jl)|*.jl|All files (*.*)|*.*"
            })
            {
                if (current != "" && Directory.Exists(Path.GetDirectoryName(current)))
                {
                    dialog.InitialDirectory = Path.GetDirectoryName(current);
                    dialog.FileName = Path.GetFileName(current);
                }
                if (dialog.ShowDialog(new ExcelWindow()) != DialogResult.OK) return;
                IncludeFiles.Choose(dialog.FileName);
            }
        }

        public void OnIncludeFile(IRibbonControl control)
        {
            string fileName = IncludeFiles.Current;
            if (fileName == "")
            {
                Inform("Choose a Julia file first: type or paste its path in the File box, pick a recent file from its list, or use Browse.");
                return;
            }
            if (!File.Exists(fileName))
            {
                Inform("File not found:\n" + fileName);
                return;
            }
            if (!JuliaFunctions.JuliaIsRunning())
            {
                Inform("Julia isn't running. Use Launch Julia to start it first.");
                return;
            }
            SetStatusBar("Including " + Path.GetFileName(fileName) + "...");
            // JuliaInclude reports failures as text starting "#", as on a worksheet.
            object result = JuliaFunctions.JuliaInclude(fileName);
            if (result is string text && text.StartsWith("#", StringComparison.Ordinal))
            {
                SetStatusBar(null);
                MessageBox.Show(new ExcelWindow(), text.Substring(1), DialogTitle, MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            IncludeFiles.AddRecent(fileName);
            RefreshFileControls();
            ShowBriefly("Included " + Path.GetFileName(fileName));
        }

        public void OnRegisterFunctions(IRibbonControl control)
        {
            if (!JuliaFunctions.JuliaIsRunning())
            {
                Inform("Julia isn't running. Use Launch Julia to start it first.");
                return;
            }
            // Registering needs a macro context, which a ribbon callback doesn't have.
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                int n = NamedFunctions.Register();
                ShowBriefly(n == 0 ? "No new or changed functions to register" :
                            n == 1 ? "Registered 1 function" : "Registered " + n + " functions");
            });
        }

        public void OnCloseJulia(IRibbonControl control)
        {
            int port = JuliaPort.GetJuliaPortOrZero();
            if (!JuliaFunctions.JuliaIsRunning())
            {
                Inform("Julia isn't running.");
                return;
            }
            DialogResult answer = MessageBox.Show(new ExcelWindow(),
                "Close the Julia session serving this Excel session? Variables and functions defined in it will be lost.",
                DialogTitle, MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2);
            if (answer != DialogResult.Yes) return;

            // Julia exits while handling the request, so no reply is expected: the error that
            // results is ignored, and whether Julia has stopped listening is checked instead.
            try { JuliaHttpClient.Post("exit()", "/eval"); } catch (Exception) { }
            var stopwatch = System.Diagnostics.Stopwatch.StartNew();
            while (JuliaHttpClient.IsListening(port, 500) && stopwatch.Elapsed.TotalSeconds < 5)
            {
                System.Threading.Thread.Sleep(100);
            }
            if (JuliaHttpClient.IsListening(port, 500))
            {
                Inform("Julia didn't close. It may be busy - try again, or close its window.");
                return;
            }
            _ribbon?.InvalidateControl("DisplayResults");
            ShowBriefly("Julia closed");
        }

        // Rebuild Objects: a new object for every worksheet handle, built by the Julia code as it
        // is now (JuliaHandles.RebuildAll); "and Recalculate All" also does a full recalculation,
        // so formulas without handles use the new code too. Not when Julia isn't running: every
        // handle cell would show an error until it is. VBA's JuliaHandleInvalidateAll runs it too.
        public void OnRebuildObjects(IRibbonControl control) => RebuildObjects(recalculateAll: false);

        public void OnRebuildObjectsRecalculateAll(IRibbonControl control) => RebuildObjects(recalculateAll: true);

        internal static void RebuildObjects(bool recalculateAll)
        {
            if (!JuliaFunctions.JuliaIsRunning())
            {
                Inform("Julia isn't running. Use Launch Julia to start it first.");
                return;
            }
            // The wait pointer shows from the click until the objects are rebuilt (see
            // FinishRebuild), or until the rebuild has nothing more to do.
            SetCursor(XlWait);
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                bool finishLater = false;
                try
                {
                    int n = JuliaHandles.RebuildAll();
                    string objects = n == 1 ? "1 object" : n + " objects";
                    if (recalculateAll)
                    {
                        // Synchronous: the cells using handles are recalculated, and their objects
                        // rebuilt, within CalculateFull.
                        SetStatusBar((n == 0 ? "Recalculating" : "Rebuilding " + objects + " and recalculating") + " all open workbooks...");
                        object app = ExcelDnaUtil.Application;
                        app.GetType().InvokeMember("CalculateFull", BindingFlags.InvokeMethod, null, app, null);
                        ShowBriefly(n == 0 ? "Recalculated all open workbooks" : "Rebuilt " + objects + " and recalculated all open workbooks");
                    }
                    else if (n == 0)
                    {
                        ShowBriefly("No handles to rebuild");
                    }
                    else
                    {
                        // The new objects reach the cells through RTD, after Excel's RTD throttle
                        // interval, so a Calculate here would come too soon (checked 2026-11-27,
                        // dotnet-addin/spike-handles/HandleRebuild.ps1).
                        object app = ExcelDnaUtil.Application;
                        bool manual = Convert.ToInt32(app.GetType().InvokeMember("Calculation", BindingFlags.GetProperty, null, app, null)) == -4135;
                        SetStatusBar("Rebuilding " + objects + "...");
                        FinishRebuild(DateTime.UtcNow.AddMilliseconds(RtdThrottleMs() + 500), manual, "Rebuilt " + objects);
                        finishLater = true;
                    }
                }
                catch (Exception ex)
                {
                    finishLater = false;
                    SetCursor(XlDefault);
                    SetStatusBar(null);
                    ShowError(ex);
                }
                finally
                {
                    if (!finishLater) SetCursor(XlDefault);
                }
            });
        }

        // Excel's XlCalculationState: not calculating, and no calculation waiting to start; and
        // calculating now.
        private const int XlDone = 0;
        private const int XlCalculating = 1;

        // The end of Rebuild Objects, once the RTD updates have had time to arrive (notBefore)
        // and Excel isn't calculating. In automatic calculation, Excel has then recalculated the
        // cells using handles, rebuilding their objects, and is done (xlDone). In manual
        // calculation it hasn't, so this calculates, as F9 does - recalculating whatever else
        // awaits calculation too - rather than leave the cells showing their old handles until
        // the user presses F9. It waits only for Excel not to be calculating: in manual
        // calculation the state is xlPending whenever cells await F9 - always, with a volatile
        // function such as RANDARRAY on a sheet - which is what this Calculate is for. Then the
        // normal pointer again. Checked every 200ms, in a macro context, which Excel gives only
        // when it isn't calculating or editing a cell.
        private static void FinishRebuild(DateTime notBefore, bool calculate, string doneMessage)
        {
            System.Threading.Tasks.Task.Delay(200).ContinueWith(_ => ExcelAsyncUtil.QueueAsMacro(() =>
            {
                bool ready;
                try
                {
                    object app = ExcelDnaUtil.Application;
                    int state = Convert.ToInt32(app.GetType().InvokeMember("CalculationState", BindingFlags.GetProperty, null, app, null));
                    ready = DateTime.UtcNow >= notBefore && (calculate ? state != XlCalculating : state == XlDone);
                    if (ready)
                    {
                        if (calculate) app.GetType().InvokeMember("Calculate", BindingFlags.InvokeMethod, null, app, null);
                        ShowBriefly(doneMessage);
                    }
                }
                catch (Exception ex)
                {
                    SetCursor(XlDefault);
                    SetStatusBar(null);
                    ShowError(ex);
                    return;
                }
                if (ready) SetCursor(XlDefault); else FinishRebuild(notBefore, calculate, doneMessage);
            }));
        }

        // Excel's RTD throttle interval in milliseconds (2000 unless changed).
        private static int RtdThrottleMs()
        {
            try
            {
                object app = ExcelDnaUtil.Application;
                object rtd = app.GetType().InvokeMember("RTD", BindingFlags.GetProperty, null, app, null);
                return Math.Max(0, Convert.ToInt32(rtd.GetType().InvokeMember("ThrottleInterval", BindingFlags.GetProperty, null, rtd, null)));
            }
            catch (Exception)
            {
                return 2000;
            }
        }

        private static void Inform(string message)
        {
            MessageBox.Show(new ExcelWindow(), message, DialogTitle, MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        // Display Results shows Julia's real setting, asked for each time the ribbon redraws the
        // toggle (when the tab first shows, after Launch, Close Julia or a click), so it's right
        // even for a session started by a JuliaLaunch formula or serve_xl. It can go stale if the
        // setting is changed in the REPL meanwhile; a click then sets it explicitly anyway.
        public bool GetDisplayResultsPressed(IRibbonControl control)
        {
            try
            {
                if (!JuliaFunctions.JuliaIsRunning()) return false;
                string wire = JuliaHttpClient.Post("CallFromExcel.display_results()", "/eval");
                return WireFormatDecode.Decode(wire) is bool on && on;
            }
            catch (Exception)
            {
                return false;
            }
        }

        public void OnDisplayResults(IRibbonControl control, bool pressed)
        {
            try
            {
                if (!JuliaFunctions.JuliaIsRunning())
                {
                    Inform("Julia isn't running. Use Launch Julia to start it first.");
                    return;
                }
                JuliaHttpClient.Post("CallFromExcel.display_results(" + (pressed ? "true" : "false") + ")", "/eval");
                ShowBriefly("Display results " + (pressed ? "on" : "off"));
            }
            catch (Exception ex)
            {
                ShowError(ex);
            }
            finally
            {
                _ribbon?.InvalidateControl("DisplayResults");   // shows Julia's actual setting
            }
        }

        public void OnHelp(IRibbonControl control)
        {
            WebPage.Open(JuliaFunctions.DocsUrl, new ExcelWindow());
        }

        public void OnAbout(IRibbonControl control)
        {
            try
            {
                using (var about = new AboutForm()) about.ShowDialog(new ExcelWindow());
            }
            catch (Exception ex)
            {
                ShowError(ex);
            }
        }

        // Excel's own mouse pointers (XlMousePointer): busy while Julia launches or objects are
        // rebuilt, and back to normal however that ends - including before any error dialog.
        private const int XlWait = 2;
        private const int XlDefault = -4143;

        private static void Launch(LaunchSettings s)
        {
            try
            {
                SetStatusBar("Launching Julia...");
                string message;
                SetCursor(XlWait);
                try
                {
                    message = JuliaLaunch.Launch(s.UseLinux, s.MinimiseWindow, s.CommandLineOptions,
                                                 s.Packages, s.BashStatements, s.TimeOut);
                }
                finally
                {
                    SetCursor(XlDefault);
                }
                JuliaFunctions.AfterLaunch();
                ShowBriefly(message);
                _ribbon?.InvalidateControl("DisplayResults");
            }
            catch (Exception ex)
            {
                SetStatusBar(null);
                ShowError(ex);
            }
        }

        private static void SetCursor(int cursor)
        {
            try
            {
                object app = ExcelDnaUtil.Application;
                app.GetType().InvokeMember("Cursor", BindingFlags.SetProperty, null, app, new object[] { cursor });
            }
            catch (Exception)
            {
                // A pointer that doesn't change is no reason to stop a launch or rebuild.
            }
        }

        // An error message - with a button to copy the Julia command that fixes it, or a link to a
        // page that helps, if it has one.
        private static void ShowError(Exception ex)
        {
            if (ex is JuliaCommandException withCommand)
            {
                using (var form = ErrorForm.For(withCommand)) form.ShowDialog(new ExcelWindow());
            }
            else if (ex is HelpLinkException withLink)
            {
                using (var form = ErrorForm.For(withLink)) form.ShowDialog(new ExcelWindow());
            }
            else
            {
                MessageBox.Show(new ExcelWindow(), ex.Message, DialogTitle, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // Excel's main window, as the owner of our dialogs, so they stay in front of Excel.
        private sealed class ExcelWindow : IWin32Window
        {
            public IntPtr Handle => ExcelDnaUtil.WindowHandle;
        }

        private const int StatusBarSeconds = 5;

        // Kept in a field so the timer isn't garbage-collected before it fires.
        private static System.Threading.Timer _statusBarTimer;

        // Shows text in Excel's status bar, then gives the status bar back to Excel after a few
        // seconds - unless something else has put its own text there meanwhile. The wait happens
        // on a timer thread; QueueAsMacro (the C# counterpart of VBA's Application.OnTime) then
        // runs the clearing on Excel's main thread when Excel is ready, e.g. not mid-edit.
        private static void ShowBriefly(string text)
        {
            SetStatusBar(text);
            _statusBarTimer?.Dispose();
            _statusBarTimer = new System.Threading.Timer(_ => ExcelAsyncUtil.QueueAsMacro(() =>
            {
                if (GetStatusBar() as string == text) SetStatusBar(null);
            }), null, StatusBarSeconds * 1000, System.Threading.Timeout.Infinite);
        }

        // Shows text in Excel's status bar; null gives the status bar back to Excel.
        private static void SetStatusBar(string text)
        {
            object app = ExcelDnaUtil.Application;
            app.GetType().InvokeMember("StatusBar", BindingFlags.SetProperty, null, app,
                new object[] { text ?? (object)false });
        }

        // The status bar's text, or false when Excel is showing its own.
        private static object GetStatusBar()
        {
            object app = ExcelDnaUtil.Application;
            return app.GetType().InvokeMember("StatusBar", BindingFlags.GetProperty, null, app, null);
        }
    }
}
