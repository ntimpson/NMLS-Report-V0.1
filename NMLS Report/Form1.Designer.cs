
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
            this.goBtn = new System.Windows.Forms.Button();
            this.openFileDialog1 = new System.Windows.Forms.OpenFileDialog();
            this.pBarText = new System.Windows.Forms.Label();
            this.progressBar1 = new System.Windows.Forms.ProgressBar();
            this.SkipCB = new System.Windows.Forms.CheckBox();
            this.dataGridView1 = new System.Windows.Forms.DataGridView();
            this.labelMcr = new System.Windows.Forms.Label();
            this.McrExcelTB = new System.Windows.Forms.TextBox();
            this.mcrBrowseBtn = new System.Windows.Forms.Button();
            this.mcrClassifyBtn = new System.Windows.Forms.Button();
            ((System.ComponentModel.ISupportInitialize)(this.dataGridView1)).BeginInit();
            this.SuspendLayout();
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(12, 287);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(92, 13);
            this.label1.TabIndex = 0;
            this.label1.Text = "Village Capital File";
            // 
            // VillageTB
            // 
            this.VillageTB.Location = new System.Drawing.Point(15, 303);
            this.VillageTB.Name = "VillageTB";
            this.VillageTB.Size = new System.Drawing.Size(338, 20);
            this.VillageTB.TabIndex = 1;
            // 
            // vilBtn
            // 
            this.vilBtn.Location = new System.Drawing.Point(359, 301);
            this.vilBtn.Name = "vilBtn";
            this.vilBtn.Size = new System.Drawing.Size(75, 23);
            this.vilBtn.TabIndex = 2;
            this.vilBtn.Text = "Browse";
            this.vilBtn.UseVisualStyleBackColor = true;
            this.vilBtn.Click += new System.EventHandler(this.VilBtn_Click);
            // 
            // goBtn
            // 
            this.goBtn.Location = new System.Drawing.Point(359, 329);
            this.goBtn.Name = "goBtn";
            this.goBtn.Size = new System.Drawing.Size(75, 23);
            this.goBtn.TabIndex = 6;
            this.goBtn.Text = "Go";
            this.goBtn.UseVisualStyleBackColor = true;
            this.goBtn.Click += new System.EventHandler(this.goBtn_Click);
            // 
            // openFileDialog1
            // 
            this.openFileDialog1.FileName = "";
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
            this.progressBar1.Location = new System.Drawing.Point(15, 329);
            this.progressBar1.Name = "progressBar1";
            this.progressBar1.Size = new System.Drawing.Size(338, 23);
            this.progressBar1.TabIndex = 8;
            // 
            // SkipCB
            // 
            this.SkipCB.AutoSize = true;
            this.SkipCB.Location = new System.Drawing.Point(453, 334);
            this.SkipCB.Name = "SkipCB";
            this.SkipCB.Size = new System.Drawing.Size(108, 17);
            this.SkipCB.TabIndex = 12;
            this.SkipCB.Text = "Skip Pool Upload";
            this.SkipCB.UseVisualStyleBackColor = true;
            // 
            // dataGridView1
            // 
            this.dataGridView1.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dataGridView1.Location = new System.Drawing.Point(15, 12);
            this.dataGridView1.Name = "dataGridView1";
            this.dataGridView1.Size = new System.Drawing.Size(546, 272);
            this.dataGridView1.TabIndex = 13;
            // 
            // labelMcr
            // 
            this.labelMcr.AutoSize = true;
            this.labelMcr.Location = new System.Drawing.Point(12, 359);
            this.labelMcr.Name = "labelMcr";
            this.labelMcr.Size = new System.Drawing.Size(96, 13);
            this.labelMcr.TabIndex = 14;
            this.labelMcr.Text = "MCR Report (xlsx)";
            // 
            // McrExcelTB
            // 
            this.McrExcelTB.Location = new System.Drawing.Point(15, 375);
            this.McrExcelTB.Name = "McrExcelTB";
            this.McrExcelTB.Size = new System.Drawing.Size(338, 20);
            this.McrExcelTB.TabIndex = 15;
            this.McrExcelTB.Text = "c:\\Users\\nbtim\\Downloads\\MCR REPORT Q1 2026.xlsx";
            // 
            // mcrBrowseBtn
            // 
            this.mcrBrowseBtn.Location = new System.Drawing.Point(359, 373);
            this.mcrBrowseBtn.Name = "mcrBrowseBtn";
            this.mcrBrowseBtn.Size = new System.Drawing.Size(75, 23);
            this.mcrBrowseBtn.TabIndex = 16;
            this.mcrBrowseBtn.Text = "Browse";
            this.mcrBrowseBtn.UseVisualStyleBackColor = true;
            this.mcrBrowseBtn.Click += new System.EventHandler(this.McrBrowseBtn_Click);
            // 
            // mcrClassifyBtn
            // 
            this.mcrClassifyBtn.Location = new System.Drawing.Point(440, 373);
            this.mcrClassifyBtn.Name = "mcrClassifyBtn";
            this.mcrClassifyBtn.Size = new System.Drawing.Size(121, 23);
            this.mcrClassifyBtn.TabIndex = 17;
            this.mcrClassifyBtn.Text = "Classify and sort rows";
            this.mcrClassifyBtn.UseVisualStyleBackColor = true;
            this.mcrClassifyBtn.Click += new System.EventHandler(this.McrClassifyBtn_Click);
            // 
            // Form1
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(571, 410);
            this.Controls.Add(this.mcrClassifyBtn);
            this.Controls.Add(this.mcrBrowseBtn);
            this.Controls.Add(this.McrExcelTB);
            this.Controls.Add(this.labelMcr);
            this.Controls.Add(this.dataGridView1);
            this.Controls.Add(this.SkipCB);
            this.Controls.Add(this.progressBar1);
            this.Controls.Add(this.pBarText);
            this.Controls.Add(this.goBtn);
            this.Controls.Add(this.vilBtn);
            this.Controls.Add(this.VillageTB);
            this.Controls.Add(this.label1);
            this.Name = "Form1";
            this.Text = "Nmls Mortgage Call Report";
            ((System.ComponentModel.ISupportInitialize)(this.dataGridView1)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox VillageTB;
        private System.Windows.Forms.Button vilBtn;
        private System.Windows.Forms.Button goBtn;
        private System.Windows.Forms.OpenFileDialog openFileDialog1;
        private System.Windows.Forms.Label pBarText;
        private System.Windows.Forms.ProgressBar progressBar1;
        private System.Windows.Forms.CheckBox SkipCB;
        private System.Windows.Forms.DataGridView dataGridView1;
        private System.Windows.Forms.Label labelMcr;
        private System.Windows.Forms.TextBox McrExcelTB;
        private System.Windows.Forms.Button mcrBrowseBtn;
        private System.Windows.Forms.Button mcrClassifyBtn;
    }
}

