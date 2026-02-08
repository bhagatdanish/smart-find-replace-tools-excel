using System;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

namespace SmartTools
{
    public partial class TaskPaneControl : UserControl
    {
        public TaskPaneControl()
        {
            InitializeComponent();
        }

        private void btnReplaceAll_Click(object sender, EventArgs e)
        {
            try
            {
                string findText = txtFind.Text;
                string replaceText = txtReplace.Text;
                bool matchCase = chkMatchCase.Checked;

                if (string.IsNullOrEmpty(findText))
                {
                    MessageBox.Show("Please enter text to find.");
                    return;
                }

                Excel.Application app = Globals.ThisAddIn.Application;
                Excel.Range activeRange = (Excel.Range)app.Selection;

                activeRange.Replace(
                    What: findText,
                    Replacement: replaceText,
                    LookAt: Excel.XlLookAt.xlPart,
                    SearchOrder: Excel.XlSearchOrder.xlByRows,
                    MatchCase: matchCase,
                    SearchFormat: false,
                    ReplaceFormat: false);

                MessageBox.Show("Find & Replace complete. Formats preserved.");
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: " + ex.Message);
            }
        }

        private void btnApplyCase_Click(object sender, EventArgs e)
        {
            try
            {
                Excel.Application app = Globals.ThisAddIn.Application;
                Excel.Range activeRange = (Excel.Range)app.Selection;

                foreach (Excel.Range cell in activeRange.Cells)
                {
                    if (cell.Value2 != null && cell.Value2 is string)
                    {
                        string val = (string)cell.Value2;
                        if (rbUpper.Checked) cell.Value2 = val.ToUpper();
                        else if (rbLower.Checked) cell.Value2 = val.ToLower();
                        else if (rbProper.Checked) cell.Value2 = System.Globalization.CultureInfo.CurrentCulture.TextInfo.ToTitleCase(val.ToLower());
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: " + ex.Message);
            }
        }
    }
}
