namespace IDCollectorAddIn
{
    partial class FormXML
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
            this.pnlTop = new System.Windows.Forms.Panel();
            this.tableLayoutPanel1 = new System.Windows.Forms.TableLayoutPanel();
            this.lbLop = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.cboLop = new System.Windows.Forms.ComboBox();
            this.lbChuong = new System.Windows.Forms.Label();
            this.cboDang = new System.Windows.Forms.ComboBox();
            this.lbDang = new System.Windows.Forms.Label();
            this.cboChuong = new System.Windows.Forms.ComboBox();
            this.lbBai = new System.Windows.Forms.Label();
            this.cboBai = new System.Windows.Forms.ComboBox();
            this.tableLayoutPanel2 = new System.Windows.Forms.TableLayoutPanel();
            this.cboHinhthuc = new System.Windows.Forms.ComboBox();
            this.cboMucdo = new System.Windows.Forms.ComboBox();
            this.butt_GanID = new System.Windows.Forms.Button();
            this.pnlSource = new System.Windows.Forms.Panel();
            this.pnlToolbar = new System.Windows.Forms.Panel();
            this.tableLayoutPanel3 = new System.Windows.Forms.TableLayoutPanel();
            this.buttSave = new System.Windows.Forms.Button();
            this.dtvProblem = new System.Windows.Forms.DataGridView();
            this.Selected = new System.Windows.Forms.DataGridViewCheckBoxColumn();
            this.IdText = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.FileId = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.NangLuc = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Rating = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.pnlTop.SuspendLayout();
            this.tableLayoutPanel1.SuspendLayout();
            this.tableLayoutPanel2.SuspendLayout();
            this.pnlToolbar.SuspendLayout();
            this.tableLayoutPanel3.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.dtvProblem)).BeginInit();
            this.SuspendLayout();
            // 
            // pnlTop
            // 
            this.pnlTop.Controls.Add(this.tableLayoutPanel1);
            this.pnlTop.Dock = System.Windows.Forms.DockStyle.Top;
            this.pnlTop.Location = new System.Drawing.Point(0, 0);
            this.pnlTop.Name = "pnlTop";
            this.pnlTop.Size = new System.Drawing.Size(368, 145);
            this.pnlTop.TabIndex = 0;
            // 
            // tableLayoutPanel1
            // 
            this.tableLayoutPanel1.ColumnCount = 2;
            this.tableLayoutPanel1.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Absolute, 70F));
            this.tableLayoutPanel1.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 100F));
            this.tableLayoutPanel1.Controls.Add(this.lbLop, 0, 0);
            this.tableLayoutPanel1.Controls.Add(this.label1, 0, 4);
            this.tableLayoutPanel1.Controls.Add(this.cboLop, 1, 0);
            this.tableLayoutPanel1.Controls.Add(this.lbChuong, 0, 1);
            this.tableLayoutPanel1.Controls.Add(this.cboDang, 1, 3);
            this.tableLayoutPanel1.Controls.Add(this.lbDang, 0, 3);
            this.tableLayoutPanel1.Controls.Add(this.cboChuong, 1, 1);
            this.tableLayoutPanel1.Controls.Add(this.lbBai, 0, 2);
            this.tableLayoutPanel1.Controls.Add(this.cboBai, 1, 2);
            this.tableLayoutPanel1.Controls.Add(this.tableLayoutPanel2, 1, 4);
            this.tableLayoutPanel1.Dock = System.Windows.Forms.DockStyle.Fill;
            this.tableLayoutPanel1.Location = new System.Drawing.Point(0, 0);
            this.tableLayoutPanel1.Name = "tableLayoutPanel1";
            this.tableLayoutPanel1.RowCount = 5;
            this.tableLayoutPanel1.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Absolute, 28F));
            this.tableLayoutPanel1.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Absolute, 28F));
            this.tableLayoutPanel1.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Absolute, 28F));
            this.tableLayoutPanel1.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Absolute, 28F));
            this.tableLayoutPanel1.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Absolute, 35F));
            this.tableLayoutPanel1.Size = new System.Drawing.Size(368, 145);
            this.tableLayoutPanel1.TabIndex = 10;
            // 
            // lbLop
            // 
            this.lbLop.Anchor = System.Windows.Forms.AnchorStyles.Left;
            this.lbLop.AutoSize = true;
            this.lbLop.Font = new System.Drawing.Font("Microsoft Sans Serif", 7.8F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbLop.Location = new System.Drawing.Point(3, 6);
            this.lbLop.Name = "lbLop";
            this.lbLop.Size = new System.Drawing.Size(33, 16);
            this.lbLop.TabIndex = 4;
            this.lbLop.Text = "Lớp";
            this.lbLop.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
            // 
            // label1
            // 
            this.label1.Anchor = System.Windows.Forms.AnchorStyles.Left;
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 7.8F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(3, 121);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(57, 16);
            this.label1.TabIndex = 9;
            this.label1.Text = "Mức độ";
            this.label1.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
            // 
            // cboLop
            // 
            this.cboLop.Anchor = System.Windows.Forms.AnchorStyles.Left;
            this.cboLop.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cboLop.DropDownWidth = 350;
            this.cboLop.FormattingEnabled = true;
            this.cboLop.Location = new System.Drawing.Point(73, 3);
            this.cboLop.Name = "cboLop";
            this.cboLop.Size = new System.Drawing.Size(100, 24);
            this.cboLop.TabIndex = 0;
            // 
            // lbChuong
            // 
            this.lbChuong.Anchor = System.Windows.Forms.AnchorStyles.Left;
            this.lbChuong.AutoSize = true;
            this.lbChuong.Font = new System.Drawing.Font("Microsoft Sans Serif", 7.8F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbChuong.Location = new System.Drawing.Point(3, 34);
            this.lbChuong.Name = "lbChuong";
            this.lbChuong.Size = new System.Drawing.Size(59, 16);
            this.lbChuong.TabIndex = 5;
            this.lbChuong.Text = "Chương";
            this.lbChuong.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
            // 
            // cboDang
            // 
            this.cboDang.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Left | System.Windows.Forms.AnchorStyles.Right)));
            this.cboDang.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cboDang.DropDownWidth = 350;
            this.cboDang.FormattingEnabled = true;
            this.cboDang.Location = new System.Drawing.Point(73, 87);
            this.cboDang.Name = "cboDang";
            this.cboDang.Size = new System.Drawing.Size(292, 24);
            this.cboDang.TabIndex = 3;
            // 
            // lbDang
            // 
            this.lbDang.Anchor = System.Windows.Forms.AnchorStyles.Left;
            this.lbDang.AutoSize = true;
            this.lbDang.Font = new System.Drawing.Font("Microsoft Sans Serif", 7.8F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbDang.Location = new System.Drawing.Point(3, 90);
            this.lbDang.Name = "lbDang";
            this.lbDang.Size = new System.Drawing.Size(44, 16);
            this.lbDang.TabIndex = 7;
            this.lbDang.Text = "Dạng";
            this.lbDang.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
            // 
            // cboChuong
            // 
            this.cboChuong.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Left | System.Windows.Forms.AnchorStyles.Right)));
            this.cboChuong.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cboChuong.DropDownWidth = 350;
            this.cboChuong.FormattingEnabled = true;
            this.cboChuong.Location = new System.Drawing.Point(73, 31);
            this.cboChuong.Name = "cboChuong";
            this.cboChuong.Size = new System.Drawing.Size(292, 24);
            this.cboChuong.TabIndex = 1;
            // 
            // lbBai
            // 
            this.lbBai.Anchor = System.Windows.Forms.AnchorStyles.Left;
            this.lbBai.AutoSize = true;
            this.lbBai.Font = new System.Drawing.Font("Microsoft Sans Serif", 7.8F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbBai.Location = new System.Drawing.Point(3, 62);
            this.lbBai.Name = "lbBai";
            this.lbBai.Size = new System.Drawing.Size(30, 16);
            this.lbBai.TabIndex = 6;
            this.lbBai.Text = "Bài";
            this.lbBai.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
            // 
            // cboBai
            // 
            this.cboBai.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Left | System.Windows.Forms.AnchorStyles.Right)));
            this.cboBai.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cboBai.DropDownWidth = 350;
            this.cboBai.FormattingEnabled = true;
            this.cboBai.Location = new System.Drawing.Point(73, 59);
            this.cboBai.Name = "cboBai";
            this.cboBai.Size = new System.Drawing.Size(292, 24);
            this.cboBai.TabIndex = 2;
            // 
            // tableLayoutPanel2
            // 
            this.tableLayoutPanel2.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Left | System.Windows.Forms.AnchorStyles.Right)));
            this.tableLayoutPanel2.ColumnCount = 3;
            this.tableLayoutPanel2.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Absolute, 100F));
            this.tableLayoutPanel2.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Absolute, 100F));
            this.tableLayoutPanel2.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 100F));
            this.tableLayoutPanel2.Controls.Add(this.cboHinhthuc, 1, 0);
            this.tableLayoutPanel2.Controls.Add(this.cboMucdo, 0, 0);
            this.tableLayoutPanel2.Controls.Add(this.butt_GanID, 2, 0);
            this.tableLayoutPanel2.Location = new System.Drawing.Point(73, 115);
            this.tableLayoutPanel2.Name = "tableLayoutPanel2";
            this.tableLayoutPanel2.RowCount = 1;
            this.tableLayoutPanel2.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Percent, 100F));
            this.tableLayoutPanel2.Size = new System.Drawing.Size(292, 28);
            this.tableLayoutPanel2.TabIndex = 10;
            // 
            // cboHinhthuc
            // 
            this.cboHinhthuc.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Left | System.Windows.Forms.AnchorStyles.Right)));
            this.cboHinhthuc.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cboHinhthuc.DropDownWidth = 350;
            this.cboHinhthuc.FormattingEnabled = true;
            this.cboHinhthuc.Location = new System.Drawing.Point(103, 3);
            this.cboHinhthuc.Name = "cboHinhthuc";
            this.cboHinhthuc.Size = new System.Drawing.Size(94, 24);
            this.cboHinhthuc.TabIndex = 12;
            // 
            // cboMucdo
            // 
            this.cboMucdo.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Left | System.Windows.Forms.AnchorStyles.Right)));
            this.cboMucdo.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cboMucdo.DropDownWidth = 350;
            this.cboMucdo.FormattingEnabled = true;
            this.cboMucdo.Location = new System.Drawing.Point(3, 3);
            this.cboMucdo.Name = "cboMucdo";
            this.cboMucdo.Size = new System.Drawing.Size(94, 24);
            this.cboMucdo.TabIndex = 9;
            // 
            // butt_GanID
            // 
            this.butt_GanID.Dock = System.Windows.Forms.DockStyle.Fill;
            this.butt_GanID.Location = new System.Drawing.Point(203, 3);
            this.butt_GanID.Name = "butt_GanID";
            this.butt_GanID.Size = new System.Drawing.Size(86, 22);
            this.butt_GanID.TabIndex = 13;
            this.butt_GanID.Text = "Gán ID";
            this.butt_GanID.UseVisualStyleBackColor = true;
            this.butt_GanID.Click += new System.EventHandler(this.butt_GanID_Click);
            // 
            // pnlSource
            // 
            this.pnlSource.Dock = System.Windows.Forms.DockStyle.Top;
            this.pnlSource.Location = new System.Drawing.Point(0, 145);
            this.pnlSource.Name = "pnlSource";
            this.pnlSource.Size = new System.Drawing.Size(368, 30);
            this.pnlSource.TabIndex = 1;
            // 
            // pnlToolbar
            // 
            this.pnlToolbar.Controls.Add(this.tableLayoutPanel3);
            this.pnlToolbar.Dock = System.Windows.Forms.DockStyle.Top;
            this.pnlToolbar.Location = new System.Drawing.Point(0, 175);
            this.pnlToolbar.Name = "pnlToolbar";
            this.pnlToolbar.Size = new System.Drawing.Size(368, 30);
            this.pnlToolbar.TabIndex = 4;
            // 
            // tableLayoutPanel3
            // 
            this.tableLayoutPanel3.ColumnCount = 2;
            this.tableLayoutPanel3.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 50F));
            this.tableLayoutPanel3.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 50F));
            this.tableLayoutPanel3.Controls.Add(this.buttSave, 0, 0);
            this.tableLayoutPanel3.Dock = System.Windows.Forms.DockStyle.Fill;
            this.tableLayoutPanel3.Location = new System.Drawing.Point(0, 0);
            this.tableLayoutPanel3.Name = "tableLayoutPanel3";
            this.tableLayoutPanel3.RowCount = 1;
            this.tableLayoutPanel3.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Percent, 100F));
            this.tableLayoutPanel3.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Absolute, 30F));
            this.tableLayoutPanel3.Size = new System.Drawing.Size(368, 30);
            this.tableLayoutPanel3.TabIndex = 0;
            // 
            // buttSave
            // 
            this.buttSave.Location = new System.Drawing.Point(3, 3);
            this.buttSave.Name = "buttSave";
            this.buttSave.Size = new System.Drawing.Size(75, 23);
            this.buttSave.TabIndex = 0;
            this.buttSave.Text = "Save";
            this.buttSave.UseVisualStyleBackColor = true;
            this.buttSave.Click += new System.EventHandler(this.buttSave_Click);
            // 
            // dtvProblem
            // 
            this.dtvProblem.AllowUserToAddRows = false;
            this.dtvProblem.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dtvProblem.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.Selected,
            this.IdText,
            this.FileId,
            this.NangLuc,
            this.Rating});
            this.dtvProblem.Dock = System.Windows.Forms.DockStyle.Fill;
            this.dtvProblem.Location = new System.Drawing.Point(0, 205);
            this.dtvProblem.Name = "dtvProblem";
            this.dtvProblem.RowHeadersWidth = 25;
            this.dtvProblem.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.dtvProblem.RowTemplate.Height = 24;
            this.dtvProblem.Size = new System.Drawing.Size(368, 248);
            this.dtvProblem.TabIndex = 5;
            // 
            // Selected
            // 
            this.Selected.DataPropertyName = "Selected";
            this.Selected.HeaderText = "Chọn";
            this.Selected.MinimumWidth = 6;
            this.Selected.Name = "Selected";
            this.Selected.Width = 45;
            // 
            // IdText
            // 
            this.IdText.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.Fill;
            this.IdText.DataPropertyName = "DisplayID";
            this.IdText.FillWeight = 120F;
            this.IdText.HeaderText = "ID";
            this.IdText.MinimumWidth = 6;
            this.IdText.Name = "IdText";
            // 
            // FileId
            // 
            this.FileId.DataPropertyName = "FileIndex";
            this.FileId.HeaderText = "File";
            this.FileId.MinimumWidth = 6;
            this.FileId.Name = "FileId";
            this.FileId.Width = 45;
            // 
            // NangLuc
            // 
            this.NangLuc.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.Fill;
            this.NangLuc.DataPropertyName = "NangLuc";
            this.NangLuc.FillWeight = 80F;
            this.NangLuc.HeaderText = "NL";
            this.NangLuc.MinimumWidth = 6;
            this.NangLuc.Name = "NangLuc";
            // 
            // Rating
            // 
            this.Rating.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.Fill;
            this.Rating.DataPropertyName = "Rating";
            this.Rating.HeaderText = "Độ hay";
            this.Rating.MinimumWidth = 6;
            this.Rating.Name = "Rating";
            // 
            // FormXML
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 16F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.Controls.Add(this.dtvProblem);
            this.Controls.Add(this.pnlToolbar);
            this.Controls.Add(this.pnlSource);
            this.Controls.Add(this.pnlTop);
            this.Name = "FormXML";
            this.Size = new System.Drawing.Size(368, 453);
            this.pnlTop.ResumeLayout(false);
            this.tableLayoutPanel1.ResumeLayout(false);
            this.tableLayoutPanel1.PerformLayout();
            this.tableLayoutPanel2.ResumeLayout(false);
            this.pnlToolbar.ResumeLayout(false);
            this.tableLayoutPanel3.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.dtvProblem)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Panel pnlTop;
        private System.Windows.Forms.Label lbDang;
        private System.Windows.Forms.Label lbBai;
        private System.Windows.Forms.Label lbChuong;
        private System.Windows.Forms.Label lbLop;
        private System.Windows.Forms.ComboBox cboDang;
        private System.Windows.Forms.ComboBox cboBai;
        private System.Windows.Forms.ComboBox cboChuong;
        private System.Windows.Forms.ComboBox cboLop;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TableLayoutPanel tableLayoutPanel1;
        private System.Windows.Forms.TableLayoutPanel tableLayoutPanel2;
        private System.Windows.Forms.ComboBox cboMucdo;
        private System.Windows.Forms.ComboBox cboHinhthuc;
        private System.Windows.Forms.Button butt_GanID;
        private System.Windows.Forms.Panel pnlSource;
        private System.Windows.Forms.Panel pnlToolbar;
        private System.Windows.Forms.DataGridView dtvProblem;
        private System.Windows.Forms.DataGridViewCheckBoxColumn Selected;
        private System.Windows.Forms.DataGridViewTextBoxColumn IdText;
        private System.Windows.Forms.DataGridViewTextBoxColumn FileId;
        private System.Windows.Forms.DataGridViewTextBoxColumn NangLuc;
        private System.Windows.Forms.DataGridViewTextBoxColumn Rating;
        private System.Windows.Forms.TableLayoutPanel tableLayoutPanel3;
        private System.Windows.Forms.Button buttSave;
    }
}
