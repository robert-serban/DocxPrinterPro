namespace DocxPrinterPro
{
    partial class Form1
    {
        /// <summary>
        ///  Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        ///  Clean up any resources being used.
        /// </summary>
        /// <param name="disposing">true if managed resources should be disposed; otherwise, false.</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Windows Form Designer generated code

        /// <summary>
        ///  Required method for Designer support - do not modify
        ///  the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            btnSelectFolder = new Button();
            txtFolderPath = new TextBox();
            txtRange = new TextBox();
            txtRepeat = new TextBox();
            chkReverse = new CheckBox();
            rtbLog = new RichTextBox();
            btnPrint = new Button();
            btnStop = new Button();
            SuspendLayout();
            // 
            // btnSelectFolder
            // 
            btnSelectFolder.Location = new Point(32, 26);
            btnSelectFolder.Name = "btnSelectFolder";
            btnSelectFolder.Size = new Size(118, 23);
            btnSelectFolder.TabIndex = 0;
            btnSelectFolder.Text = "Selectează Folder";
            btnSelectFolder.UseVisualStyleBackColor = true;
            btnSelectFolder.Click += btnSelectFolder_Click;
            // 
            // txtFolderPath
            // 
            txtFolderPath.Location = new Point(166, 26);
            txtFolderPath.Name = "txtFolderPath";
            txtFolderPath.ReadOnly = true;
            txtFolderPath.Size = new Size(571, 23);
            txtFolderPath.TabIndex = 1;
            // 
            // txtRange
            // 
            txtRange.Location = new Point(32, 72);
            txtRange.Name = "txtRange";
            txtRange.Size = new Size(145, 23);
            txtRange.TabIndex = 2;
            txtRange.Text = "\"1-15\" (Exemplu interval)";
            // 
            // txtRepeat
            // 
            txtRepeat.Location = new Point(211, 72);
            txtRepeat.Name = "txtRepeat";
            txtRepeat.Size = new Size(184, 23);
            txtRepeat.TabIndex = 3;
            txtRepeat.Text = "\"10=2,11=2\" (Exemplu repetări)";
            // 
            // chkReverse
            // 
            chkReverse.AutoSize = true;
            chkReverse.Location = new Point(438, 74);
            chkReverse.Name = "chkReverse";
            chkReverse.Size = new Size(102, 19);
            chkReverse.TabIndex = 4;
            chkReverse.Text = "Ordine Inversă";
            chkReverse.UseVisualStyleBackColor = true;
            chkReverse.CheckedChanged += checkBox1_CheckedChanged;
            // 
            // rtbLog
            // 
            rtbLog.Location = new Point(32, 149);
            rtbLog.Name = "rtbLog";
            rtbLog.ReadOnly = true;
            rtbLog.ScrollBars = RichTextBoxScrollBars.Vertical;
            rtbLog.Size = new Size(705, 289);
            rtbLog.TabIndex = 5;
            rtbLog.Text = "";
            // 
            // btnPrint
            // 
            btnPrint.BackColor = SystemColors.Highlight;
            btnPrint.ForeColor = SystemColors.ControlLight;
            btnPrint.Location = new Point(627, 70);
            btnPrint.Name = "btnPrint";
            btnPrint.Size = new Size(110, 23);
            btnPrint.TabIndex = 6;
            btnPrint.Text = "START PRINTARE";
            btnPrint.UseVisualStyleBackColor = false;
            btnPrint.Click += btnPrint_Click;
            // 
            // btnStop
            // 
            btnStop.BackColor = SystemColors.ControlDark;
            btnStop.ForeColor = SystemColors.ControlLight;
            btnStop.Location = new Point(627, 100);
            btnStop.Name = "btnStop";
            btnStop.Size = new Size(110, 23);
            btnStop.TabIndex = 7;
            btnStop.Text = "OPREȘTE";
            btnStop.UseVisualStyleBackColor = false;
            btnStop.Enabled = false;
            btnStop.Click += btnStop_Click;
            // 
            // Form1
            // 
            AutoScaleDimensions = new SizeF(7F, 15F);
            AutoScaleMode = AutoScaleMode.Font;
            ClientSize = new Size(800, 450);
            Controls.Add(btnStop);
            Controls.Add(btnPrint);
            Controls.Add(rtbLog);
            Controls.Add(chkReverse);
            Controls.Add(txtRepeat);
            Controls.Add(txtRange);
            Controls.Add(txtFolderPath);
            Controls.Add(btnSelectFolder);
            Name = "Form1";
            Text = "Form1";
            ResumeLayout(false);
            PerformLayout();
        }

        #endregion

        private Button btnSelectFolder;
        private TextBox txtFolderPath;
        private TextBox txtRange;
        private TextBox txtRepeat;
        private CheckBox chkReverse;
        private RichTextBox rtbLog;
        private Button btnPrint;
        private Button btnStop;

        private void checkBox1_CheckedChanged(object sender, EventArgs e)
        {
            // You can leave this empty or add your logic here
        }
    }
}
