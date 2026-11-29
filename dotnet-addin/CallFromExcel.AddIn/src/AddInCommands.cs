using System;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;

namespace CallFromExcel.AddIn
{
    // Lets the COM server run the add-in's own code after a launch, include or eval, so that VBA's
    // jl.JuliaLaunch, jl.JuliaInclude and jl.JuliaEval are followed by what follows their
    // worksheet namesakes: rebuilding handles and registering exposed functions. The COM server
    // runs in a separate copy of this assembly (see HandlePattern) that can't see the add-in's
    // state, so it asks Excel to run the add-in's commands (JuliaFunctions.AfterLaunchCommand
    // and AfterChangeCommand) with Application.Run. Uses no Excel-DNA types.
    internal static class AddInCommands
    {
        internal const string AfterLaunch = "JuliaAfterLaunch";
        internal const string AfterChange = "JuliaAfterChange";

        // This Excel's Application object, found once.
        private static object application;

        // The exposed version (JuliaHttpClient.LastExposedVersion) last passed on to the add-in.
        private static string lastPassedOn;

        // After a reply from JuliaInclude or JuliaEval: runs the AfterChange command, unless the
        // reply's exposed version is the one last passed on, or there was no reply. Application.Run
        // costs about as much as a small JuliaCall, so a JuliaEval that exposes nothing
        // skips it. This copy of the assembly can't see what the add-in registered, so it
        // compares with what it last passed on: the add-in's own check decides whether to register.
        internal static void AfterReply()
        {
            string version = JuliaHttpClient.LastExposedVersion;
            if (version == null || version == lastPassedOn) return;
            if (Run(AfterChange)) lastPassedOn = version;
        }

        // Runs the add-in's command; false if it can't: outside Excel, with no workbook window to
        // find Excel through, or with the add-in not loaded - the COM server works without it,
        // and then there's nothing to rebuild or register.
        internal static bool Run(string command)
        {
            try
            {
                if (application == null) application = FindApplication();
                if (application == null) return false;
                application.GetType().InvokeMember("Run", BindingFlags.InvokeMethod, null, application, new object[] { command });
                return true;
            }
            catch (Exception)
            {
                // TargetInvocationException/COMException from Run when the add-in isn't loaded.
                return false;
            }
        }

        // Excel's object model for this process, through a workbook window (class EXCEL7, in
        // XLDESK, in the main window XLMAIN), which gives its Window object, whose Application
        // is the one this process runs - unlike GetActiveObject("Excel.Application"), which
        // gives whichever Excel registered first.
        private static object FindApplication()
        {
            uint pid = (uint)System.Diagnostics.Process.GetCurrentProcess().Id;
            IntPtr excel7 = IntPtr.Zero;
            EnumWindows((hWnd, lParam) =>
            {
                GetWindowThreadProcessId(hWnd, out uint windowPid);
                if (windowPid != pid || ClassName(hWnd) != "XLMAIN") return true;
                IntPtr desk = FindWindowEx(hWnd, IntPtr.Zero, "XLDESK", null);
                if (desk != IntPtr.Zero) excel7 = FindWindowEx(desk, IntPtr.Zero, "EXCEL7", null);
                return excel7 == IntPtr.Zero;
            }, IntPtr.Zero);
            if (excel7 == IntPtr.Zero) return null;

            Guid iidIDispatch = new Guid("00020400-0000-0000-C000-000000000046");
            if (AccessibleObjectFromWindow(excel7, OBJID_NATIVEOM, ref iidIDispatch, out object window) != 0 || window == null)
                return null;
            return window.GetType().InvokeMember("Application", BindingFlags.GetProperty, null, window, null);
        }

        private static string ClassName(IntPtr hWnd)
        {
            var sb = new StringBuilder(256);
            GetClassName(hWnd, sb, sb.Capacity);
            return sb.ToString();
        }

        private const uint OBJID_NATIVEOM = 0xFFFFFFF0;

        private delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern bool EnumWindows(EnumWindowsProc lpEnumFunc, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern IntPtr FindWindowEx(IntPtr hWndParent, IntPtr hWndChildAfter, string lpszClass, string lpszWindow);

        [DllImport("oleacc.dll")]
        private static extern int AccessibleObjectFromWindow(IntPtr hwnd, uint dwObjectID, ref Guid riid,
            [MarshalAs(UnmanagedType.IDispatch)] out object ppvObject);
    }
}
