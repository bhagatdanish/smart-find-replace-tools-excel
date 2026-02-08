using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;
using Extensibility;

namespace SmartTools
{
    [ComVisible(true)]
    [Guid("6F863920-7F21-4D4A-9E12-32B0A3C26123")]
    [ProgId("SmartTools.ExcelAddIn")]
    [ClassInterface(ClassInterfaceType.AutoDual)]
    public class SmartToolsAddIn : IDTExtensibility2, Office.IRibbonExtensibility
    {
        private Excel.Application _app;

        public void OnConnection(object Application, ext_ConnectMode ConnectMode, object AddInInst, ref Array custom)
        {
            _app = (Excel.Application)Application;
        }

        public void OnStartupComplete(ref Array custom)
        {
        }

        public string GetCustomUI(string RibbonID)
        {
            return @"<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui'>
                        <ribbon>
                            <tabs>
                                <tab id='SmartToolsTab' label='Smart Tools'>
                                    <group id='ToolsGroup' label='Edit toolkit'>
                                        <button id='btnFindReplace' label='Find &amp; Replace (Keep Format)' size='large' imageMso='FileProperties' onAction='OnFindReplace' />
                                        <button id='btnCaseChange' label='Case Change (UPPER)' size='large' imageMso='FontColorSearch' onAction='OnCaseChange' />
                                        <button id='btnCaseLower' label='Case Change (lower)' size='large' imageMso='ReviewReviewingPane' onAction='OnCaseChange' />
                                    </group>
                                </tab>
                            </tabs>
                        </ribbon>
                      </customUI>";
        }

        public void OnFindReplace(Office.IRibbonControl control)
        {
            try {
                FindReplaceDialog dialog = new FindReplaceDialog(_app);
                dialog.Show();
            } catch (Exception ex) {
                MessageBox.Show("Error opening dialog: " + ex.ToString());
            }
        }

        public void OnCaseChange(Office.IRibbonControl control)
        {
            try {
                Excel.Range range = (Excel.Range)_app.Selection;
                string mode = control.Id.Contains("Lower") ? "LOWER" : "UPPER";
                
                int count = 0;
                foreach (Excel.Range cell in range.Cells)
                {
                    if (cell.Value2 != null && cell.Value2 is string)
                    {
                        string val = cell.Value2.ToString();
                        cell.Value2 = (mode == "UPPER") ? val.ToUpper() : val.ToLower();
                        count++;
                    }
                }
                MessageBox.Show("Case Changed for " + count + " cells to " + mode + ".", "Smart Tools");
            } catch (Exception ex) {
                MessageBox.Show("Error: " + ex.Message);
            }
        }

        public void OnDisconnection(ext_DisconnectMode RemoveMode, ref Array custom) { }
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { }
    }
}
