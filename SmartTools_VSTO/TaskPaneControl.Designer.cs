namespace SmartTools
{
    partial class TaskPaneControl
    {
        private System.ComponentModel.IContainer components = null;

        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Component Designer generated code
        private void InitializeComponent()
        {
            this.txtFind = new System.Windows.Forms.TextBox();
            this.txtReplace = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.btnReplaceAll = new System.Windows.Forms.Button();
            this.chkMatchCase = new System.Windows.Forms.CheckBox();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.rbUpper = new System.Windows.Forms.RadioButton();
            this.rbLower = new System.Windows.Forms.RadioButton();
            this.rbProper = new System.Windows.Forms.RadioButton();
            this.btnApplyCase = new System.Windows.Forms.Button();
            this.groupBox1.SuspendLayout();
            this.SuspendLayout();
            // txtFind
            this.txtFind.Location = new System.Drawing.Point(15, 30);
            this.txtFind.Size = new System.Drawing.Size(200, 20);
            // txtReplace
            this.txtReplace.Location = new System.Drawing.Point(15, 80);
            this.txtReplace.Size = new System.Drawing.Size(200, 20);
            // btnReplaceAll
            this.btnReplaceAll.Location = new System.Drawing.Point(15, 110);
            this.btnReplaceAll.Size = new System.Drawing.Size(100, 30);
            this.btnReplaceAll.Text = "Replace All";
            this.btnReplaceAll.Click += new System.EventHandler(this.btnReplaceAll_Click);
            // groupBox1
            this.groupBox1.Controls.Add(this.rbUpper);
            this.groupBox1.Controls.Add(this.rbLower);
            this.groupBox1.Controls.Add(this.rbProper);
            this.groupBox1.Controls.Add(this.btnApplyCase);
            this.groupBox1.Location = new System.Drawing.Point(15, 160);
            this.groupBox1.Size = new System.Drawing.Size(200, 150);
            this.groupBox1.Text = "Case Change";
            // ... (Simplified layout for demo)
            this.Controls.Add(this.txtFind);
            this.Controls.Add(this.txtReplace);
            this.Controls.Add(this.btnReplaceAll);
            this.Controls.Add(this.groupBox1);
            this.Name = "TaskPaneControl";
            this.Size = new System.Drawing.Size(250, 500);
            this.groupBox1.ResumeLayout(false);
            this.ResumeLayout(false);
            this.PerformLayout();
        }
        #endregion

        private System.Windows.Forms.TextBox txtFind;
        private System.Windows.Forms.TextBox txtReplace;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Button btnReplaceAll;
        private System.Windows.Forms.CheckBox chkMatchCase;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.RadioButton rbUpper;
        private System.Windows.Forms.RadioButton rbLower;
        private System.Windows.Forms.RadioButton rbProper;
        private System.Windows.Forms.Button btnApplyCase;
    }
}
