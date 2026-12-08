namespace IDCollectorAddIn.SubForms
{
    partial class SelectFiles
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
            this.tblPanelTop = new System.Windows.Forms.TableLayoutPanel();
            this.lstFilePath = new System.Windows.Forms.ListBox();
            this.tblPanelDown = new System.Windows.Forms.TableLayoutPanel();
            this.buttOK = new System.Windows.Forms.Button();
            this.buttDelete = new System.Windows.Forms.Button();
            this.buttSelect = new System.Windows.Forms.Button();
            this.buttCancel = new System.Windows.Forms.Button();
            this.tblPanelTop.SuspendLayout();
            this.tblPanelDown.SuspendLayout();
            this.SuspendLayout();
            // 
            // tblPanelTop
            // 
            this.tblPanelTop.ColumnCount = 1;
            this.tblPanelTop.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 100F));
            this.tblPanelTop.Controls.Add(this.lstFilePath, 0, 0);
            this.tblPanelTop.Controls.Add(this.tblPanelDown, 0, 1);
            this.tblPanelTop.Dock = System.Windows.Forms.DockStyle.Fill;
            this.tblPanelTop.Location = new System.Drawing.Point(0, 0);
            this.tblPanelTop.Name = "tblPanelTop";
            this.tblPanelTop.Padding = new System.Windows.Forms.Padding(12);
            this.tblPanelTop.RowCount = 2;
            this.tblPanelTop.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Percent, 100F));
            this.tblPanelTop.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Absolute, 42F));
            this.tblPanelTop.Size = new System.Drawing.Size(442, 253);
            this.tblPanelTop.TabIndex = 0;
            // 
            // lstFilePath
            // 
            this.lstFilePath.Dock = System.Windows.Forms.DockStyle.Fill;
            this.lstFilePath.Font = new System.Drawing.Font("Microsoft Sans Serif", 10.2F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lstFilePath.FormattingEnabled = true;
            this.lstFilePath.HorizontalScrollbar = true;
            this.lstFilePath.ItemHeight = 20;
            this.lstFilePath.Location = new System.Drawing.Point(15, 15);
            this.lstFilePath.Margin = new System.Windows.Forms.Padding(3, 3, 3, 10);
            this.lstFilePath.Name = "lstFilePath";
            this.lstFilePath.Size = new System.Drawing.Size(412, 174);
            this.lstFilePath.TabIndex = 0;
            // 
            // tblPanelDown
            // 
            this.tblPanelDown.ColumnCount = 9;
            this.tblPanelDown.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Absolute, 20F));
            this.tblPanelDown.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 25F));
            this.tblPanelDown.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Absolute, 20F));
            this.tblPanelDown.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 25F));
            this.tblPanelDown.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Absolute, 20F));
            this.tblPanelDown.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 25F));
            this.tblPanelDown.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Absolute, 20F));
            this.tblPanelDown.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 25F));
            this.tblPanelDown.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Absolute, 20F));
            this.tblPanelDown.Controls.Add(this.buttOK, 5, 0);
            this.tblPanelDown.Controls.Add(this.buttDelete, 3, 0);
            this.tblPanelDown.Controls.Add(this.buttSelect, 1, 0);
            this.tblPanelDown.Controls.Add(this.buttCancel, 7, 0);
            this.tblPanelDown.Dock = System.Windows.Forms.DockStyle.Fill;
            this.tblPanelDown.Location = new System.Drawing.Point(15, 202);
            this.tblPanelDown.Name = "tblPanelDown";
            this.tblPanelDown.RowCount = 1;
            this.tblPanelDown.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Percent, 100F));
            this.tblPanelDown.Size = new System.Drawing.Size(412, 36);
            this.tblPanelDown.TabIndex = 1;
            // 
            // buttOK
            // 
            this.buttOK.Dock = System.Windows.Forms.DockStyle.Fill;
            this.buttOK.Location = new System.Drawing.Point(219, 3);
            this.buttOK.Name = "buttOK";
            this.buttOK.Size = new System.Drawing.Size(72, 30);
            this.buttOK.TabIndex = 2;
            this.buttOK.Text = "OK";
            this.buttOK.UseVisualStyleBackColor = true;
            this.buttOK.Click += new System.EventHandler(this.buttOK_Click);
            // 
            // buttDelete
            // 
            this.buttDelete.Dock = System.Windows.Forms.DockStyle.Fill;
            this.buttDelete.Location = new System.Drawing.Point(121, 3);
            this.buttDelete.Name = "buttDelete";
            this.buttDelete.Size = new System.Drawing.Size(72, 30);
            this.buttDelete.TabIndex = 1;
            this.buttDelete.Text = "Xóa File";
            this.buttDelete.UseVisualStyleBackColor = true;
            // 
            // buttSelect
            // 
            this.buttSelect.Dock = System.Windows.Forms.DockStyle.Fill;
            this.buttSelect.Location = new System.Drawing.Point(23, 3);
            this.buttSelect.Name = "buttSelect";
            this.buttSelect.Size = new System.Drawing.Size(72, 30);
            this.buttSelect.TabIndex = 0;
            this.buttSelect.Text = "Chọn File";
            this.buttSelect.UseVisualStyleBackColor = true;
            this.buttSelect.Click += new System.EventHandler(this.buttSelect_Click);
            // 
            // buttCancel
            // 
            this.buttCancel.Dock = System.Windows.Forms.DockStyle.Fill;
            this.buttCancel.Location = new System.Drawing.Point(317, 3);
            this.buttCancel.Name = "buttCancel";
            this.buttCancel.Size = new System.Drawing.Size(72, 30);
            this.buttCancel.TabIndex = 3;
            this.buttCancel.Text = "Cancel";
            this.buttCancel.UseVisualStyleBackColor = true;
            this.buttCancel.Click += new System.EventHandler(this.buttCancel_Click);
            // 
            // SelectFiles
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 16F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(442, 253);
            this.ControlBox = false;
            this.Controls.Add(this.tblPanelTop);
            this.Name = "SelectFiles";
            this.Text = "Chọn các file docx chứa câu hỏi";
            this.tblPanelTop.ResumeLayout(false);
            this.tblPanelDown.ResumeLayout(false);
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TableLayoutPanel tblPanelTop;
        private System.Windows.Forms.ListBox lstFilePath;
        private System.Windows.Forms.TableLayoutPanel tblPanelDown;
        private System.Windows.Forms.Button buttSelect;
        private System.Windows.Forms.Button buttOK;
        private System.Windows.Forms.Button buttDelete;
        private System.Windows.Forms.Button buttCancel;
    }
}