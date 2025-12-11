using System;
using System.Windows.Forms;
using Microsoft.Office.Core;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;

namespace Planken
{
    [System.Runtime.InteropServices.ComVisible(true)]
    [System.Runtime.InteropServices.ClassInterface(System.Runtime.InteropServices.ClassInterfaceType.None)]
    public class Ribbon1 : Office.IRibbonExtensibility
    {
        private Office.IRibbonUI ribbon;

        public Ribbon1()
        {
        }

        public string GetCustomUI(string ribbonID)
        {
            System.Diagnostics.Debug.WriteLine("=== Ribbon1.GetCustomUI CALLED ===");
            System.Diagnostics.Debug.WriteLine("RibbonID: " + ribbonID);
            
            // Возвращаем XML для Ribbon
            string ribbonXML = 
                "<?xml version=\"1.0\" encoding=\"UTF-8\"?>" +
                "<customUI xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\" onLoad=\"Ribbon_Load\">" +
                "  <ribbon>" +
                "    <tabs>" +
                "      <tab id=\"tab227\" label=\"227 Tools\">" +
                "        <group id=\"groupReports\" label=\"Отчёты\">" +
                "          <button id=\"btnLumberReport\"" +
                "                  label=\"Отчёт по пиломатериалу\"" +
                "                  size=\"large\"" +
                "                  imageMso=\"HappyFace\"" +
                "                  onAction=\"OnLumberReportClick\" />" +
                "        </group>" +
                "      </tab>" +
                "    </tabs>" +
                "  </ribbon>" +
                "</customUI>";
            
            System.Diagnostics.Debug.WriteLine("Returning Ribbon XML");
            return ribbonXML;
        }

        public void Ribbon_Load(Office.IRibbonUI ribbonUI)
        {
            System.Diagnostics.Debug.WriteLine("=== Ribbon1.Ribbon_Load CALLED ===");
            this.ribbon = ribbonUI;
        }

        public void OnLumberReportClick(Office.IRibbonControl control)
        {
            try
            {
                System.Diagnostics.Debug.WriteLine("=== OnLumberReportClick CALLED ===");
                Globals.ThisAddIn.GenerateLumberReport();
                MessageBox.Show("Отчёт сформирован на Лист2.", "Готово",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Ошибка при формировании отчёта:\r\n" + ex.Message,
                    "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }
}
