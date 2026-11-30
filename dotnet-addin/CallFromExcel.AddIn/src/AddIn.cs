using ExcelDna.Integration;
using ExcelDna.IntelliSense;

namespace CallFromExcel.AddIn
{
    // Embeds the IntelliSense display server into this add-in's own .xll, so users get
    // formula-bar IntelliSense (from the [ExcelFunction]/[ExcelArgument] descriptions of the
    // add-in's functions, and for functions exposed from Julia, from their docstrings -
    // NamedFunctions refreshes it after registering them) without separately installing/loading ExcelDna.IntelliSense*.xll.
    // Only one display server is active per Excel instance (newest version wins if another
    // add-in also embeds one) - see https://github.com/Excel-DNA/IntelliSense/wiki.
    public class AddIn : IExcelAddIn
    {
        public void AutoOpen()
        {
            // Before Install: IntelliSense only reads the file if it exists when it starts.
            IntelliSenseFile.Write(new IntelliSenseFile.Function[0], out _);
            IntelliSenseServer.Install();
        }

        public void AutoClose()
        {
            IntelliSenseServer.Uninstall();
        }
    }
}
