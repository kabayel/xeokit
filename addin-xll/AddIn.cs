// Excel-DNA entry point: Excel calls AutoOpen when the XLL loads and AutoClose when it is removed.
using ExcelDna.Integration;

namespace XktAddin
{
    public class AddIn : IExcelAddIn
    {
        public void AutoOpen()
        {
            Log.Write("AutoOpen");
        }

        public void AutoClose()
        {
            Log.Write("AutoClose");
        }
    }
}
