using System;
using System.Windows.Forms;
using OfficeOpenXml;

namespace EasyExcelApp
{
    static class Program
    {
        [STAThread]
        static void Main()
        {
            ExcelPackage.License.SetNonCommercialPersonal("사용자명");

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new Form1());
        }
    }
}