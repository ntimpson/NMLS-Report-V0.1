
namespace NMLS_Report
{
    partial class Form1
    {
        /// <summary>
        /// Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        /// Clean up any resources being used.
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
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            this.label1 = new System.Windows.Forms.Label();
            this.VillageTB = new System.Windows.Forms.TextBox();
            this.vilBtn = new System.Windows.Forms.Button();
            this.label2 = new System.Windows.Forms.Label();
            this.dovTB = new System.Windows.Forms.TextBox();
            this.dovBtn = new System.Windows.Forms.Button();
            this.goBtn = new System.Windows.Forms.Button();
            this.openFileDialog1 = new System.Windows.Forms.OpenFileDialog();
            this.pBarText = new System.Windows.Forms.Label();
            this.progressBar1 = new System.Windows.Forms.ProgressBar();
            this.label3 = new System.Windows.Forms.Label();
            this.VLoanModTB = new System.Windows.Forms.TextBox();
            this.VLMBrowse = new System.Windows.Forms.Button();
            this.SkipCB = new System.Windows.Forms.CheckBox();
            this.SuspendLayout();
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(13, 13);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(92, 13);
            this.label1.TabIndex = 0;
            this.label1.Text = "Village Capital File";
            // 
            // VillageTB
            // 
            this.VillageTB.Location = new System.Drawing.Point(16, 29);
            this.VillageTB.Name = "VillageTB";
            this.VillageTB.Size = new System.Drawing.Size(338, 20);
            this.VillageTB.TabIndex = 1;
            // 
            // vilBtn
            // 
            this.vilBtn.Location = new System.Drawing.Point(360, 27);
            this.vilBtn.Name = "vilBtn";
            this.vilBtn.Size = new System.Drawing.Size(75, 23);
            this.vilBtn.TabIndex = 2;
            this.vilBtn.Text = "Browse";
            this.vilBtn.UseVisualStyleBackColor = true;
            this.vilBtn.Click += new System.EventHandler(this.VilBtn_Click);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(13, 91);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(61, 13);
            this.label2.TabIndex = 3;
            this.label2.Text = "Dovenmule";
            // 
            // dovTB
            // 
            this.dovTB.Location = new System.Drawing.Point(16, 107);
            this.dovTB.Name = "dovTB";
            this.dovTB.Size = new System.Drawing.Size(338, 20);
            this.dovTB.TabIndex = 4;
            // 
            // dovBtn
            // 
            this.dovBtn.Location = new System.Drawing.Point(360, 105);
            this.dovBtn.Name = "dovBtn";
            this.dovBtn.Size = new System.Drawing.Size(75, 23);
            this.dovBtn.TabIndex = 5;
            this.dovBtn.Text = "Browse";
            this.dovBtn.UseVisualStyleBackColor = true;
            this.dovBtn.Click += new System.EventHandler(this.DovBtn_Click);
            // 
            // goBtn
            // 
            this.goBtn.Location = new System.Drawing.Point(360, 138);
            this.goBtn.Name = "goBtn";
            this.goBtn.Size = new System.Drawing.Size(75, 23);
            this.goBtn.TabIndex = 6;
            this.goBtn.Text = "Go";
            this.goBtn.UseVisualStyleBackColor = true;
            this.goBtn.Click += new System.EventHandler(this.goBtn_Click);
            // 
            // openFileDialog1
            // 
            this.openFileDialog1.FileName = "openFileDialog1";
            // 
            // pBarText
            // 
            this.pBarText.AutoSize = true;
            this.pBarText.Location = new System.Drawing.Point(16, 96);
            this.pBarText.Name = "pBarText";
            this.pBarText.Size = new System.Drawing.Size(0, 13);
            this.pBarText.TabIndex = 7;
            // 
            // progressBar1
            // 
            this.progressBar1.Location = new System.Drawing.Point(16, 138);
            this.progressBar1.Name = "progressBar1";
            this.progressBar1.Size = new System.Drawing.Size(338, 23);
            this.progressBar1.TabIndex = 8;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Location = new System.Drawing.Point(13, 52);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(108, 13);
            this.label3.TabIndex = 9;
            this.label3.Text = "Village Loan Mod File";
            // 
            // VLoanModTB
            // 
            this.VLoanModTB.Location = new System.Drawing.Point(16, 68);
            this.VLoanModTB.Name = "VLoanModTB";
            this.VLoanModTB.Size = new System.Drawing.Size(338, 20);
            this.VLoanModTB.TabIndex = 10;
            // 
            // VLMBrowse
            // 
            this.VLMBrowse.Location = new System.Drawing.Point(360, 66);
            this.VLMBrowse.Name = "VLMBrowse";
            this.VLMBrowse.Size = new System.Drawing.Size(75, 23);
            this.VLMBrowse.TabIndex = 11;
            this.VLMBrowse.Text = "Browse";
            this.VLMBrowse.UseVisualStyleBackColor = true;
            this.VLMBrowse.Click += new System.EventHandler(this.VLMBrowse_Click);
            // 
            // SkipCB
            // 
            this.SkipCB.AutoSize = true;
            this.SkipCB.Location = new System.Drawing.Point(454, 143);
            this.SkipCB.Name = "SkipCB";
            this.SkipCB.Size = new System.Drawing.Size(108, 17);
            this.SkipCB.TabIndex = 12;
            this.SkipCB.Text = "Skip Pool Upload";
            this.SkipCB.UseVisualStyleBackColor = true;
            // 
            // Form1
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(571, 178);
            this.Controls.Add(this.SkipCB);
            this.Controls.Add(this.VLMBrowse);
            this.Controls.Add(this.VLoanModTB);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.progressBar1);
            this.Controls.Add(this.pBarText);
            this.Controls.Add(this.goBtn);
            this.Controls.Add(this.dovBtn);
            this.Controls.Add(this.dovTB);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.vilBtn);
            this.Controls.Add(this.VillageTB);
            this.Controls.Add(this.label1);
            this.Name = "Form1";
            this.Text = "Nmls Mortgage Call Report";
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox VillageTB;
        private System.Windows.Forms.Button vilBtn;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox dovTB;
        private System.Windows.Forms.Button dovBtn;
        private System.Windows.Forms.Button goBtn;
        private System.Windows.Forms.OpenFileDialog openFileDialog1;
        private System.Windows.Forms.Label pBarText;
        private System.Windows.Forms.ProgressBar progressBar1;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox VLoanModTB;
        private System.Windows.Forms.Button VLMBrowse;
        private System.Windows.Forms.CheckBox SkipCB;
    }
}

