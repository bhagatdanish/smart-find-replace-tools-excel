using System;
using System.Drawing;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

namespace SmartTools
{
    public class FindReplaceDialog : Form
    {
        private Excel.Application _app;
        private ComboBox cmbFind;
        private Button btnFindAll;
        private CheckBox chkKeepFormat;
        private CheckBox chkMatchCase;
        private CheckBox chkEntireCell;
        private RadioButton rbEntireSheet;
        private RadioButton rbSelectionOnly;
        private TabControl tabs;

        public FindReplaceDialog(Excel.Application app)
        {
            _app = app;
            InitializeComponent();
        }

        private void InitializeComponent()
        {
            this.Text = "Advanced Find and Replace";
            this.Size = new Size(420, 550);
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.StartPosition = FormStartPosition.CenterScreen;
            this.BackColor = Color.White;
            this.Font = new Font("Segoe UI", 9);

            // Top Area: Find and Find All
            Label lblFind = new Label() { Text = "Find what:", Location = new Point(15, 15), AutoSize = true };
            cmbFind = new ComboBox() { Location = new Point(15, 35), Width = 280 };
            btnFindAll = new Button()
            {
                Text = "Find All",
                Location = new Point(305, 33),
                Size = new Size(85, 28),
                BackColor = Color.FromArgb(43, 114, 192),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat
            };
            btnFindAll.Click += BtnFindAll_Click;

            // Tabs
            tabs = new TabControl() { Location = new Point(15, 75), Size = new Size(375, 380) };
            TabPage tpSearchIn = new TabPage("Search in");
            tpSearchIn.BackColor = Color.White;

            // Options Group inside Tab
            GroupBox gbOptions = new GroupBox() 
            { 
                Text = "Options", 
                Location = new Point(10, 10), 
                Size = new Size(350, 330),
                FlatStyle = FlatStyle.Flat
            };

            // Keep Format (NEW)
            chkKeepFormat = new CheckBox()
            {
                Text = "Keep Format (Rich Text)",
                Location = new Point(15, 30),
                AutoSize = true,
                ForeColor = Color.FromArgb(0, 102, 204),
                Font = new Font("Segoe UI", 9, FontStyle.Bold)
            };

            // Range options
            Label lblSearchWithin = new Label() { Text = "Search within:", Location = new Point(15, 65), AutoSize = true };
            rbEntireSheet = new RadioButton() { Text = "Entire Sheet", Location = new Point(15, 85), Checked = true, AutoSize = true };
            rbSelectionOnly = new RadioButton() { Text = "Selection Only", Location = new Point(120, 85), AutoSize = true };

            // Match options
            Label lblMatch = new Label() { Text = "Match options:", Location = new Point(15, 120), AutoSize = true };
            chkMatchCase = new CheckBox() { Text = "Match case", Location = new Point(15, 140), AutoSize = true };
            chkEntireCell = new CheckBox() { Text = "Entire cell", Location = new Point(15, 165), AutoSize = true };

            // Footer branding
            Label lblBranding = new Label()
            {
                Text = "Smart Tools | v1.0",
                Location = new Point(15, 470),
                ForeColor = Color.Gray,
                AutoSize = true
            };

            gbOptions.Controls.Add(chkKeepFormat);
            gbOptions.Controls.Add(lblSearchWithin);
            gbOptions.Controls.Add(rbEntireSheet);
            gbOptions.Controls.Add(rbSelectionOnly);
            gbOptions.Controls.Add(lblMatch);
            gbOptions.Controls.Add(chkMatchCase);
            gbOptions.Controls.Add(chkEntireCell);

            tpSearchIn.Controls.Add(gbOptions);
            tabs.TabPages.Add(tpSearchIn);
            tabs.TabPages.Add(new TabPage("Search results"));

            this.Controls.Add(lblFind);
            this.Controls.Add(cmbFind);
            this.Controls.Add(btnFindAll);
            this.Controls.Add(tabs);
            this.Controls.Add(lblBranding);
        }

        private void BtnFindAll_Click(object sender, EventArgs e)
        {
            string findText = cmbFind.Text;
            if (string.IsNullOrEmpty(findText)) return;

            string replaceText = Microsoft.VisualBasic.Interaction.InputBox("Enter replacement text:", "Replace All", "");
            if (string.IsNullOrEmpty(replaceText) && MessageBox.Show("Replacement text is empty. Continue?", "Warning", MessageBoxButtons.YesNo) != DialogResult.Yes) 
                return;

            PerformFindReplace(findText, replaceText);
        }

        private void PerformFindReplace(string findText, string replaceText)
        {
            try
            {
                Excel.Range searchRange;
                if (rbSelectionOnly.Checked)
                    searchRange = _app.Selection as Excel.Range;
                else
                    searchRange = _app.ActiveSheet.UsedRange;

                if (searchRange == null) return;

                int replacements = 0;
                StringComparison sc = chkMatchCase.Checked ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;

                foreach (Excel.Range cell in searchRange.Cells)
                {
                    if (cell.Value2 == null) continue;
                    string cellText = cell.Text.ToString();
                    
                    if (chkKeepFormat.Checked)
                    {
                        // Logic for Keep Format (XLAM style)
                        int index = cellText.IndexOf(findText, sc);
                        while (index != -1)
                        {
                            cell.Characters[index + 1, findText.Length].Text = replaceText;
                            replacements++;
                            cellText = cell.Text.ToString();
                            index = cellText.IndexOf(findText, index + replaceText.Length, sc);
                        }
                    }
                    else
                    {
                        // Standard fast replace
                        if (cellText.IndexOf(findText, sc) != -1)
                        {
                            cell.Replace(findText, replaceText, 
                                chkEntireCell.Checked ? Excel.XlLookAt.xlWhole : Excel.XlLookAt.xlPart, 
                                Excel.XlSearchOrder.xlByRows, 
                                chkMatchCase.Checked, 
                                false, false, false);
                            replacements++;
                        }
                    }
                }

                MessageBox.Show("Replacements done: " + replacements, "Success");
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: " + ex.Message);
            }
        }
    }
}
