namespace IDCollectorAddIn
{
    partial class FormGenTask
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

        #region Component Designer generated code

        /// <summary> 
        /// Required method for Designer support - do not modify 
        /// the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            this.splitContainer1 = new System.Windows.Forms.SplitContainer();
            this.button1 = new System.Windows.Forms.Button();
            this.dtvProblem = new System.Windows.Forms.DataGridView();
            this.ID = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.PA1 = new System.Windows.Forms.DataGridViewCheckBoxColumn();
            this.PA2 = new System.Windows.Forms.DataGridViewCheckBoxColumn();
            this.PA3 = new System.Windows.Forms.DataGridViewCheckBoxColumn();
            this.PA4 = new System.Windows.Forms.DataGridViewCheckBoxColumn();
            this.dapan = new System.Windows.Forms.DataGridViewTextBoxColumn();
            ((System.ComponentModel.ISupportInitialize)(this.splitContainer1)).BeginInit();
            this.splitContainer1.Panel1.SuspendLayout();
            this.splitContainer1.Panel2.SuspendLayout();
            this.splitContainer1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.dtvProblem)).BeginInit();
            this.SuspendLayout();
            // 
            // splitContainer1
            // 
            this.splitContainer1.Dock = System.Windows.Forms.DockStyle.Fill;
            this.splitContainer1.Location = new System.Drawing.Point(0, 0);
            this.splitContainer1.Name = "splitContainer1";
            this.splitContainer1.Orientation = System.Windows.Forms.Orientation.Horizontal;
            // 
            // splitContainer1.Panel1
            // 
            this.splitContainer1.Panel1.Controls.Add(this.button1);
            // 
            // splitContainer1.Panel2
            // 
            this.splitContainer1.Panel2.Controls.Add(this.dtvProblem);
            this.splitContainer1.Size = new System.Drawing.Size(319, 486);
            this.splitContainer1.SplitterDistance = 106;
            this.splitContainer1.TabIndex = 0;
            // 
            // button1
            // 
            this.button1.Location = new System.Drawing.Point(141, 53);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(75, 23);
            this.button1.TabIndex = 0;
            this.button1.Text = "button1";
            this.button1.UseVisualStyleBackColor = true;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // dtvProblem
            // 
            this.dtvProblem.AllowUserToAddRows = false;
            this.dtvProblem.AllowUserToDeleteRows = false;
            this.dtvProblem.AutoSizeColumnsMode = System.Windows.Forms.DataGridViewAutoSizeColumnsMode.Fill;
            this.dtvProblem.CellBorderStyle = System.Windows.Forms.DataGridViewCellBorderStyle.Raised;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 7.8F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.False;
            this.dtvProblem.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.dtvProblem.ColumnHeadersHeight = 29;
            this.dtvProblem.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.ID,
            this.PA1,
            this.PA2,
            this.PA3,
            this.PA4,
            this.dapan});
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle2.BackColor = System.Drawing.SystemColors.Window;
            dataGridViewCellStyle2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle2.ForeColor = System.Drawing.SystemColors.ControlText;
            dataGridViewCellStyle2.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle2.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle2.WrapMode = System.Windows.Forms.DataGridViewTriState.False;
            this.dtvProblem.DefaultCellStyle = dataGridViewCellStyle2;
            this.dtvProblem.Dock = System.Windows.Forms.DockStyle.Fill;
            this.dtvProblem.Location = new System.Drawing.Point(0, 0);
            this.dtvProblem.Name = "dtvProblem";
            this.dtvProblem.ReadOnly = true;
            this.dtvProblem.RowHeadersVisible = false;
            this.dtvProblem.RowHeadersWidth = 51;
            this.dtvProblem.RowTemplate.DefaultCellStyle.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            this.dtvProblem.RowTemplate.Height = 24;
            this.dtvProblem.Size = new System.Drawing.Size(319, 376);
            this.dtvProblem.TabIndex = 1;
            // 
            // ID
            // 
            this.ID.DataPropertyName = "ID";
            this.ID.HeaderText = "Câu";
            this.ID.MinimumWidth = 6;
            this.ID.Name = "ID";
            this.ID.ReadOnly = true;
            // 
            // PA1
            // 
            this.PA1.DataPropertyName = "PA1";
            this.PA1.HeaderText = "PA1";
            this.PA1.MinimumWidth = 6;
            this.PA1.Name = "PA1";
            this.PA1.ReadOnly = true;
            this.PA1.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.PA1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.Automatic;
            // 
            // PA2
            // 
            this.PA2.DataPropertyName = "PA2";
            this.PA2.HeaderText = "PA2";
            this.PA2.MinimumWidth = 6;
            this.PA2.Name = "PA2";
            this.PA2.ReadOnly = true;
            this.PA2.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.PA2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.Automatic;
            // 
            // PA3
            // 
            this.PA3.DataPropertyName = "PA3";
            this.PA3.HeaderText = "PA3";
            this.PA3.MinimumWidth = 6;
            this.PA3.Name = "PA3";
            this.PA3.ReadOnly = true;
            this.PA3.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.PA3.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.Automatic;
            // 
            // PA4
            // 
            this.PA4.DataPropertyName = "PA4";
            this.PA4.HeaderText = "PA4";
            this.PA4.MinimumWidth = 6;
            this.PA4.Name = "PA4";
            this.PA4.ReadOnly = true;
            this.PA4.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.PA4.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.Automatic;
            // 
            // dapan
            // 
            this.dapan.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.Fill;
            this.dapan.DataPropertyName = "dapan";
            this.dapan.FillWeight = 150F;
            this.dapan.HeaderText = "Đáp án";
            this.dapan.MinimumWidth = 6;
            this.dapan.Name = "dapan";
            this.dapan.ReadOnly = true;
            // 
            // FormGenTask
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 16F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.Controls.Add(this.splitContainer1);
            this.Name = "FormGenTask";
            this.Size = new System.Drawing.Size(319, 486);
            this.Load += new System.EventHandler(this.FormGenTask_Load);
            this.splitContainer1.Panel1.ResumeLayout(false);
            this.splitContainer1.Panel2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.splitContainer1)).EndInit();
            this.splitContainer1.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.dtvProblem)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.SplitContainer splitContainer1;
        internal System.Windows.Forms.DataGridView dtvProblem;
        private System.Windows.Forms.DataGridViewTextBoxColumn ID;
        private System.Windows.Forms.DataGridViewCheckBoxColumn PA1;
        private System.Windows.Forms.DataGridViewCheckBoxColumn PA2;
        private System.Windows.Forms.DataGridViewCheckBoxColumn PA3;
        private System.Windows.Forms.DataGridViewCheckBoxColumn PA4;
        private System.Windows.Forms.DataGridViewTextBoxColumn dapan;
        private System.Windows.Forms.Button button1;
    }
}
