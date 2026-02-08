using System;
using Microsoft.Office.Tools;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;

namespace SmartTools
{
    public partial class ThisAddIn
    {
        public CustomTaskPane TaskPane { get; private set; }
        private TaskPaneControl taskPaneControl;

        private void ThisAddIn_Startup(object sender, System.EventArgs e)
        {
            taskPaneControl = new TaskPaneControl();
            TaskPane = this.CustomTaskPanes.Add(taskPaneControl, "Smart Tools");
            TaskPane.Width = 300;
            TaskPane.Visible = false;
        }

        private void ThisAddIn_Shutdown(object sender, System.EventArgs e)
        {
        }

        protected override Office.IRibbonExtensibility CreateRibbonExtensibilityObject()
        {
            return new Ribbon();
        }

        #region VSTO generated code
        private void InternalStartup()
        {
            this.Startup += new System.EventHandler(ThisAddIn_Startup);
            this.Shutdown += new System.EventHandler(ThisAddIn_Shutdown);
        }
        #endregion
    }
}
