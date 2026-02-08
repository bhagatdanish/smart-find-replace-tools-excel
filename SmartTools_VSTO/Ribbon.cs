using System;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using Office = Microsoft.Office.Core;

namespace SmartTools
{
    [ComVisible(true)]
    public class Ribbon : Office.IRibbonExtensibility
    {
        private Office.IRibbonUI ribbon;

        public Ribbon() { }

        public string GetCustomUI(string ribbonID)
        {
            return GetResourceText("SmartTools.Ribbon.xml");
        }

        public void OnRibbonLoad(Office.IRibbonUI ribbon)
        {
            this.ribbon = ribbon;
        }

        public void OnTaskPaneButtonClick(Office.IRibbonControl control)
        {
            Globals.ThisAddIn.TaskPane.Visible = !Globals.ThisAddIn.TaskPane.Visible;
        }

        private static string GetResourceText(string resourceName)
        {
            Assembly asm = Assembly.GetExecutingAssembly();
            string[] resourceNames = asm.GetManifestResourceNames();
            for (int i = 0; i < resourceNames.Length; ++i)
            {
                if (string.Compare(resourceName, resourceNames[i], StringComparison.OrdinalIgnoreCase) == 0)
                {
                    using (StreamReader resourceReader = new StreamReader(asm.GetManifestResourceStream(resourceNames[i])))
                    {
                        if (resourceReader != null)
                        {
                            return resourceReader.ReadToEnd();
                        }
                    }
                }
            }
            return null;
        }
    }

    // Helper to access Globals.ThisAddIn
    internal static class Globals
    {
        public static ThisAddIn ThisAddIn { get; set; }
    }
}
