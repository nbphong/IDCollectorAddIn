namespace IDCollectorAddIn.SubForms
{
    partial class DiaglogShuffle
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
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.butt_dest = new System.Windows.Forms.Button();
            this.tB_Dest = new System.Windows.Forms.TextBox();
            this.label6 = new System.Windows.Forms.Label();
            this.tB_allExamCode = new System.Windows.Forms.TextBox();
            this.label5 = new System.Windows.Forms.Label();
            this.cb_num = new System.Windows.Forms.ComboBox();
            this.label4 = new System.Windows.Forms.Label();
            this.checkBox2 = new System.Windows.Forms.CheckBox();
            this.checkBox1 = new System.Windows.Forms.CheckBox();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.label3 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.label0 = new System.Windows.Forms.Label();
            this.butt_OK = new System.Windows.Forms.Button();
            this.butt_demau = new System.Windows.Forms.Button();
            this.butt_cancel = new System.Windows.Forms.Button();
            this.butt_tieude = new System.Windows.Forms.Button();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.butt_dest);
            this.groupBox1.Controls.Add(this.tB_Dest);
            this.groupBox1.Controls.Add(this.label6);
            this.groupBox1.Controls.Add(this.tB_allExamCode);
            this.groupBox1.Controls.Add(this.label5);
            this.groupBox1.Controls.Add(this.cb_num);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.checkBox2);
            this.groupBox1.Controls.Add(this.checkBox1);
            this.groupBox1.Location = new System.Drawing.Point(15, 94);
            this.groupBox1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.groupBox1.Size = new System.Drawing.Size(589, 135);
            this.groupBox1.TabIndex = 6;
            this.groupBox1.TabStop = false;
            // 
            // butt_dest
            // 
            this.butt_dest.Enabled = false;
            this.butt_dest.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.butt_dest.Location = new System.Drawing.Point(484, 64);
            this.butt_dest.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.butt_dest.Name = "butt_dest";
            this.butt_dest.Size = new System.Drawing.Size(89, 27);
            this.butt_dest.TabIndex = 10;
            this.butt_dest.Text = "Thay đổi";
            this.butt_dest.TextImageRelation = System.Windows.Forms.TextImageRelation.ImageBeforeText;
            this.butt_dest.UseVisualStyleBackColor = true;
            this.butt_dest.Click += new System.EventHandler(this.butt_dest_Click);
            // 
            // tB_Dest
            // 
            this.tB_Dest.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.tB_Dest.Location = new System.Drawing.Point(180, 64);
            this.tB_Dest.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.tB_Dest.Name = "tB_Dest";
            this.tB_Dest.Size = new System.Drawing.Size(297, 24);
            this.tB_Dest.TabIndex = 9;
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.Location = new System.Drawing.Point(13, 64);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(109, 18);
            this.label6.TabIndex = 8;
            this.label6.Text = "Thư mục lưu đề";
            // 
            // tB_allExamCode
            // 
            this.tB_allExamCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.tB_allExamCode.Location = new System.Drawing.Point(357, 26);
            this.tB_allExamCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.tB_allExamCode.Name = "tB_allExamCode";
            this.tB_allExamCode.Size = new System.Drawing.Size(216, 24);
            this.tB_allExamCode.TabIndex = 7;
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.Location = new System.Drawing.Point(296, 28);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(49, 18);
            this.label5.TabIndex = 6;
            this.label5.Text = "Mã đề";
            // 
            // cb_num
            // 
            this.cb_num.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.cb_num.FormattingEnabled = true;
            this.cb_num.Items.AddRange(new object[] {
            "0",
            "1",
            "2",
            "3",
            "4",
            "5",
            "6",
            "7",
            "8"});
            this.cb_num.Location = new System.Drawing.Point(180, 26);
            this.cb_num.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.cb_num.Name = "cb_num";
            this.cb_num.Size = new System.Drawing.Size(63, 26);
            this.cb_num.TabIndex = 5;
            this.cb_num.SelectedIndexChanged += new System.EventHandler(this.cb_num_SelectedIndexChanged);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(13, 27);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(138, 18);
            this.label4.TabIndex = 4;
            this.label4.Text = "Số lượng đề hoán vị";
            // 
            // checkBox2
            // 
            this.checkBox2.AutoSize = true;
            this.checkBox2.Checked = true;
            this.checkBox2.CheckState = System.Windows.Forms.CheckState.Checked;
            this.checkBox2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.checkBox2.Location = new System.Drawing.Point(299, 107);
            this.checkBox2.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.checkBox2.Name = "checkBox2";
            this.checkBox2.Size = new System.Drawing.Size(262, 22);
            this.checkBox2.TabIndex = 3;
            this.checkBox2.Text = "Hoán vị các phương án trắc nghiệm";
            this.checkBox2.UseVisualStyleBackColor = true;
            // 
            // checkBox1
            // 
            this.checkBox1.AutoSize = true;
            this.checkBox1.Checked = true;
            this.checkBox1.CheckState = System.Windows.Forms.CheckState.Checked;
            this.checkBox1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.checkBox1.Location = new System.Drawing.Point(17, 107);
            this.checkBox1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.checkBox1.Name = "checkBox1";
            this.checkBox1.Size = new System.Drawing.Size(239, 22);
            this.checkBox1.TabIndex = 2;
            this.checkBox1.Text = "Hoán vị các câu trong mỗi phần";
            this.checkBox1.UseVisualStyleBackColor = true;
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.label3);
            this.groupBox2.Controls.Add(this.label2);
            this.groupBox2.Controls.Add(this.label1);
            this.groupBox2.Controls.Add(this.label0);
            this.groupBox2.Location = new System.Drawing.Point(15, 12);
            this.groupBox2.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.groupBox2.Size = new System.Drawing.Size(589, 76);
            this.groupBox2.TabIndex = 7;
            this.groupBox2.TabStop = false;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.Location = new System.Drawing.Point(296, 50);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(110, 18);
            this.label3.TabIndex = 9;
            this.label3.Text = "Số câu tự luận: ";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Location = new System.Drawing.Point(13, 50);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(220, 18);
            this.label2.TabIndex = 8;
            this.label2.Text = "Số câu trắc nghiệm trả lời ngắn: ";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(296, 21);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(209, 18);
            this.label1.TabIndex = 7;
            this.label1.Text = "Số câu trắc nghiệm Đúng-Sai: ";
            // 
            // label0
            // 
            this.label0.AutoSize = true;
            this.label0.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label0.ForeColor = System.Drawing.Color.Blue;
            this.label0.Location = new System.Drawing.Point(13, 21);
            this.label0.Name = "label0";
            this.label0.Size = new System.Drawing.Size(243, 18);
            this.label0.TabIndex = 6;
            this.label0.Text = "Số câu trắc nghiệm nhiều lựa chọn: ";
            // 
            // butt_OK
            // 
            this.butt_OK.Location = new System.Drawing.Point(612, 69);
            this.butt_OK.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.butt_OK.Name = "butt_OK";
            this.butt_OK.Size = new System.Drawing.Size(112, 39);
            this.butt_OK.TabIndex = 8;
            this.butt_OK.Text = "Trộn đề";
            this.butt_OK.UseVisualStyleBackColor = true;
            this.butt_OK.Click += new System.EventHandler(this.butt_OK_Click);
            // 
            // butt_demau
            // 
            this.butt_demau.Location = new System.Drawing.Point(612, 24);
            this.butt_demau.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.butt_demau.Name = "butt_demau";
            this.butt_demau.Size = new System.Drawing.Size(113, 39);
            this.butt_demau.TabIndex = 10;
            this.butt_demau.Text = "Tạo đề mẫu";
            this.butt_demau.UseVisualStyleBackColor = true;
            this.butt_demau.Click += new System.EventHandler(this.butt_demau_Click);
            // 
            // butt_cancel
            // 
            this.butt_cancel.Location = new System.Drawing.Point(611, 159);
            this.butt_cancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.butt_cancel.Name = "butt_cancel";
            this.butt_cancel.Size = new System.Drawing.Size(112, 39);
            this.butt_cancel.TabIndex = 9;
            this.butt_cancel.Text = "Đóng";
            this.butt_cancel.UseVisualStyleBackColor = true;
            this.butt_cancel.Click += new System.EventHandler(this.butt_cancel_Click);
            // 
            // butt_tieude
            // 
            this.butt_tieude.Location = new System.Drawing.Point(612, 114);
            this.butt_tieude.Margin = new System.Windows.Forms.Padding(4, 4, 4, 4);
            this.butt_tieude.Name = "butt_tieude";
            this.butt_tieude.Size = new System.Drawing.Size(113, 39);
            this.butt_tieude.TabIndex = 11;
            this.butt_tieude.Text = "Tiêu đề trang";
            this.butt_tieude.UseVisualStyleBackColor = true;
            this.butt_tieude.Click += new System.EventHandler(this.butt_tieude_Click);
            // 
            // DiaglogShuffle
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 16F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(735, 241);
            this.Controls.Add(this.butt_tieude);
            this.Controls.Add(this.butt_demau);
            this.Controls.Add(this.butt_cancel);
            this.Controls.Add(this.butt_OK);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog;
            this.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "DiaglogShuffle";
            this.ShowIcon = false;
            this.Text = "Trộn đề";
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            this.groupBox2.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.CheckBox checkBox2;
        private System.Windows.Forms.CheckBox checkBox1;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label0;
        private System.Windows.Forms.Button butt_OK;
        internal System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.Button butt_demau;
        private System.Windows.Forms.TextBox tB_allExamCode;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.ComboBox cb_num;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Button butt_cancel;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Button butt_dest;
        private System.Windows.Forms.TextBox tB_Dest;
        private System.Windows.Forms.Button butt_tieude;
    }
}