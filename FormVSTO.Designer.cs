using System.Runtime.InteropServices;

namespace IDCollectorAddIn
{
    partial class FormVSTO
    {
        /// <summary> 
        /// Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary> 
        /// Clean up any resources being used.
        /// </summary>
        /// <param name="disposing">true if managed resources should be disposed; otherwise, false.</param>
        /*protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }*/
        
        #region Component Designer generated code

        /// <summary> 
        /// Required method for Designer support - do not modify 
        /// the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle4 = new System.Windows.Forms.DataGridViewCellStyle();
            this.splitContainer1 = new System.Windows.Forms.SplitContainer();
            this.tabControl1 = new System.Windows.Forms.TabControl();
            this.tabPage1 = new System.Windows.Forms.TabPage();
            this.panel1 = new System.Windows.Forms.Panel();
            this.button1 = new System.Windows.Forms.Button();
            this.cboHinhthuc = new System.Windows.Forms.ComboBox();
            this.butt_GanID = new System.Windows.Forms.Button();
            this.cboChuong = new System.Windows.Forms.ComboBox();
            this.label5 = new System.Windows.Forms.Label();
            this.cboMucdo = new System.Windows.Forms.ComboBox();
            this.cboDang = new System.Windows.Forms.ComboBox();
            this.cboBai = new System.Windows.Forms.ComboBox();
            this.label4 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.cboLop = new System.Windows.Forms.ComboBox();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.radioButton6 = new System.Windows.Forms.RadioButton();
            this.radioButton5 = new System.Windows.Forms.RadioButton();
            this.radioButton4 = new System.Windows.Forms.RadioButton();
            this.radioButton3 = new System.Windows.Forms.RadioButton();
            this.radioButton2 = new System.Windows.Forms.RadioButton();
            this.radioButton1 = new System.Windows.Forms.RadioButton();
            this.tabPage2 = new System.Windows.Forms.TabPage();
            this.butt_xoa = new System.Windows.Forms.Button();
            this.panel2 = new System.Windows.Forms.Panel();
            this.cboDohay = new System.Windows.Forms.ComboBox();
            this.label8 = new System.Windows.Forms.Label();
            this.cboNguon = new System.Windows.Forms.ComboBox();
            this.label7 = new System.Windows.Forms.Label();
            this.cboNL = new System.Windows.Forms.ComboBox();
            this.tBNangluc = new System.Windows.Forms.TextBox();
            this.label6 = new System.Windows.Forms.Label();
            this.butt_GanNL = new System.Windows.Forms.Button();
            this.tabPage3 = new System.Windows.Forms.TabPage();
            this.butt_Delete = new System.Windows.Forms.Button();
            this.panel3 = new System.Windows.Forms.Panel();
            this.chkBox2 = new System.Windows.Forms.CheckBox();
            this.chkBox1 = new System.Windows.Forms.CheckBox();
            this.button4 = new System.Windows.Forms.Button();
            this.button3 = new System.Windows.Forms.Button();
            this.butt_find = new System.Windows.Forms.Button();
            this.rtbProblem = new System.Windows.Forms.RichTextBox();
            this.dtvProblem = new System.Windows.Forms.DataGridView();
            this.Col_selected = new System.Windows.Forms.DataGridViewCheckBoxColumn();
            this.Col_IDText = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.nangluc = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.rating = new System.Windows.Forms.DataGridViewTextBoxColumn();
            ((System.ComponentModel.ISupportInitialize)(this.splitContainer1)).BeginInit();
            this.splitContainer1.Panel1.SuspendLayout();
            this.splitContainer1.Panel2.SuspendLayout();
            this.splitContainer1.SuspendLayout();
            this.tabControl1.SuspendLayout();
            this.tabPage1.SuspendLayout();
            this.panel1.SuspendLayout();
            this.groupBox1.SuspendLayout();
            this.tabPage2.SuspendLayout();
            this.panel2.SuspendLayout();
            this.tabPage3.SuspendLayout();
            this.panel3.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.dtvProblem)).BeginInit();
            this.SuspendLayout();
            // 
            // splitContainer1
            // 
            this.splitContainer1.Dock = System.Windows.Forms.DockStyle.Fill;
            this.splitContainer1.FixedPanel = System.Windows.Forms.FixedPanel.Panel1;
            this.splitContainer1.Location = new System.Drawing.Point(0, 0);
            this.splitContainer1.Margin = new System.Windows.Forms.Padding(2);
            this.splitContainer1.Name = "splitContainer1";
            this.splitContainer1.Orientation = System.Windows.Forms.Orientation.Horizontal;
            // 
            // splitContainer1.Panel1
            // 
            this.splitContainer1.Panel1.Controls.Add(this.tabControl1);
            // 
            // splitContainer1.Panel2
            // 
            this.splitContainer1.Panel2.Controls.Add(this.dtvProblem);
            this.splitContainer1.Size = new System.Drawing.Size(401, 672);
            this.splitContainer1.SplitterDistance = 278;
            this.splitContainer1.TabIndex = 0;
            // 
            // tabControl1
            // 
            this.tabControl1.Controls.Add(this.tabPage1);
            this.tabControl1.Controls.Add(this.tabPage2);
            this.tabControl1.Controls.Add(this.tabPage3);
            this.tabControl1.Dock = System.Windows.Forms.DockStyle.Fill;
            this.tabControl1.Location = new System.Drawing.Point(0, 0);
            this.tabControl1.Margin = new System.Windows.Forms.Padding(2);
            this.tabControl1.Name = "tabControl1";
            this.tabControl1.SelectedIndex = 0;
            this.tabControl1.Size = new System.Drawing.Size(401, 278);
            this.tabControl1.TabIndex = 0;
            // 
            // tabPage1
            // 
            this.tabPage1.BackColor = System.Drawing.Color.AliceBlue;
            this.tabPage1.Controls.Add(this.panel1);
            this.tabPage1.Controls.Add(this.groupBox1);
            this.tabPage1.Location = new System.Drawing.Point(4, 25);
            this.tabPage1.Margin = new System.Windows.Forms.Padding(2);
            this.tabPage1.Name = "tabPage1";
            this.tabPage1.Padding = new System.Windows.Forms.Padding(2);
            this.tabPage1.Size = new System.Drawing.Size(393, 249);
            this.tabPage1.TabIndex = 0;
            this.tabPage1.Text = "Chương-Bài-Dạng";
            // 
            // panel1
            // 
            this.panel1.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
            this.panel1.Controls.Add(this.button1);
            this.panel1.Controls.Add(this.cboHinhthuc);
            this.panel1.Controls.Add(this.butt_GanID);
            this.panel1.Controls.Add(this.cboChuong);
            this.panel1.Controls.Add(this.label5);
            this.panel1.Controls.Add(this.cboMucdo);
            this.panel1.Controls.Add(this.cboDang);
            this.panel1.Controls.Add(this.cboBai);
            this.panel1.Controls.Add(this.label4);
            this.panel1.Controls.Add(this.label3);
            this.panel1.Controls.Add(this.label2);
            this.panel1.Controls.Add(this.label1);
            this.panel1.Controls.Add(this.cboLop);
            this.panel1.Location = new System.Drawing.Point(6, 6);
            this.panel1.Margin = new System.Windows.Forms.Padding(2);
            this.panel1.Name = "panel1";
            this.panel1.Size = new System.Drawing.Size(368, 154);
            this.panel1.TabIndex = 13;
            // 
            // button1
            // 
            this.button1.Location = new System.Drawing.Point(282, 11);
            this.button1.Margin = new System.Windows.Forms.Padding(2);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(75, 22);
            this.button1.TabIndex = 24;
            this.button1.Text = "button1";
            this.button1.UseVisualStyleBackColor = true;
            this.button1.Click += new System.EventHandler(this.button1_Click_1);
            // 
            // cboHinhthuc
            // 
            this.cboHinhthuc.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
            this.cboHinhthuc.FormattingEnabled = true;
            this.cboHinhthuc.Location = new System.Drawing.Point(182, 126);
            this.cboHinhthuc.Margin = new System.Windows.Forms.Padding(2);
            this.cboHinhthuc.Name = "cboHinhthuc";
            this.cboHinhthuc.Size = new System.Drawing.Size(95, 24);
            this.cboHinhthuc.TabIndex = 23;
            // 
            // butt_GanID
            // 
            this.butt_GanID.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Right)));
            this.butt_GanID.Location = new System.Drawing.Point(282, 126);
            this.butt_GanID.Margin = new System.Windows.Forms.Padding(2);
            this.butt_GanID.Name = "butt_GanID";
            this.butt_GanID.Size = new System.Drawing.Size(82, 26);
            this.butt_GanID.TabIndex = 22;
            this.butt_GanID.Text = "Gán ID";
            this.butt_GanID.UseVisualStyleBackColor = true;
            this.butt_GanID.Click += new System.EventHandler(this.butt_GanID_Click);
            // 
            // cboChuong
            // 
            this.cboChuong.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
            this.cboChuong.Font = new System.Drawing.Font("Microsoft Sans Serif", 7.8F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.cboChuong.FormattingEnabled = true;
            this.cboChuong.Location = new System.Drawing.Point(70, 36);
            this.cboChuong.Margin = new System.Windows.Forms.Padding(2);
            this.cboChuong.Name = "cboChuong";
            this.cboChuong.Size = new System.Drawing.Size(296, 24);
            this.cboChuong.TabIndex = 21;
            // 
            // label5
            // 
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 7.8F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.Location = new System.Drawing.Point(6, 129);
            this.label5.Margin = new System.Windows.Forms.Padding(2, 0, 2, 0);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(58, 22);
            this.label5.TabIndex = 20;
            this.label5.Text = "Mức độ";
            // 
            // cboMucdo
            // 
            this.cboMucdo.Font = new System.Drawing.Font("Microsoft Sans Serif", 7.8F, ((System.Drawing.FontStyle)((System.Drawing.FontStyle.Bold | System.Drawing.FontStyle.Italic))), System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.cboMucdo.FormattingEnabled = true;
            this.cboMucdo.Location = new System.Drawing.Point(70, 126);
            this.cboMucdo.Margin = new System.Windows.Forms.Padding(2);
            this.cboMucdo.Name = "cboMucdo";
            this.cboMucdo.Size = new System.Drawing.Size(108, 24);
            this.cboMucdo.TabIndex = 19;
            // 
            // cboDang
            // 
            this.cboDang.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
            this.cboDang.Font = new System.Drawing.Font("Microsoft Sans Serif", 7.8F, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.cboDang.Location = new System.Drawing.Point(70, 96);
            this.cboDang.Margin = new System.Windows.Forms.Padding(2);
            this.cboDang.Name = "cboDang";
            this.cboDang.Size = new System.Drawing.Size(296, 24);
            this.cboDang.TabIndex = 18;
            // 
            // cboBai
            // 
            this.cboBai.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
            this.cboBai.Font = new System.Drawing.Font("Microsoft Sans Serif", 7.8F, ((System.Drawing.FontStyle)((System.Drawing.FontStyle.Bold | System.Drawing.FontStyle.Italic))), System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.cboBai.FormattingEnabled = true;
            this.cboBai.Location = new System.Drawing.Point(70, 66);
            this.cboBai.Margin = new System.Windows.Forms.Padding(2);
            this.cboBai.Name = "cboBai";
            this.cboBai.Size = new System.Drawing.Size(296, 24);
            this.cboBai.TabIndex = 17;
            // 
            // label4
            // 
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 7.8F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(6, 98);
            this.label4.Margin = new System.Windows.Forms.Padding(2, 0, 2, 0);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(54, 24);
            this.label4.TabIndex = 16;
            this.label4.Text = "Dạng";
            // 
            // label3
            // 
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 7.8F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(6, 69);
            this.label3.Margin = new System.Windows.Forms.Padding(2, 0, 2, 0);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(59, 26);
            this.label3.TabIndex = 15;
            this.label3.Text = "Bài";
            // 
            // label2
            // 
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 7.8F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(6, 40);
            this.label2.Margin = new System.Windows.Forms.Padding(2, 0, 2, 0);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(59, 24);
            this.label2.TabIndex = 14;
            this.label2.Text = "Chương";
            // 
            // label1
            // 
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 7.8F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(6, 11);
            this.label1.Margin = new System.Windows.Forms.Padding(2, 0, 2, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(58, 18);
            this.label1.TabIndex = 13;
            this.label1.Text = "Lớp";
            // 
            // cboLop
            // 
            this.cboLop.Font = new System.Drawing.Font("Microsoft Sans Serif", 7.8F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.cboLop.FormattingEnabled = true;
            this.cboLop.Location = new System.Drawing.Point(70, 6);
            this.cboLop.Margin = new System.Windows.Forms.Padding(2);
            this.cboLop.Name = "cboLop";
            this.cboLop.Size = new System.Drawing.Size(82, 24);
            this.cboLop.TabIndex = 12;
            // 
            // groupBox1
            // 
            this.groupBox1.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
            this.groupBox1.Controls.Add(this.radioButton6);
            this.groupBox1.Controls.Add(this.radioButton5);
            this.groupBox1.Controls.Add(this.radioButton4);
            this.groupBox1.Controls.Add(this.radioButton3);
            this.groupBox1.Controls.Add(this.radioButton2);
            this.groupBox1.Controls.Add(this.radioButton1);
            this.groupBox1.Location = new System.Drawing.Point(8, 165);
            this.groupBox1.Margin = new System.Windows.Forms.Padding(2);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Padding = new System.Windows.Forms.Padding(2);
            this.groupBox1.Size = new System.Drawing.Size(366, 72);
            this.groupBox1.TabIndex = 12;
            this.groupBox1.TabStop = false;
            // 
            // radioButton6
            // 
            this.radioButton6.AutoSize = true;
            this.radioButton6.Location = new System.Drawing.Point(238, 35);
            this.radioButton6.Margin = new System.Windows.Forms.Padding(2);
            this.radioButton6.Name = "radioButton6";
            this.radioButton6.Size = new System.Drawing.Size(103, 20);
            this.radioButton6.TabIndex = 5;
            this.radioButton6.TabStop = true;
            this.radioButton6.Text = "Câu đã chọn";
            this.radioButton6.UseVisualStyleBackColor = true;
            // 
            // radioButton5
            // 
            this.radioButton5.AutoSize = true;
            this.radioButton5.Location = new System.Drawing.Point(238, 11);
            this.radioButton5.Margin = new System.Windows.Forms.Padding(2);
            this.radioButton5.Name = "radioButton5";
            this.radioButton5.Size = new System.Drawing.Size(66, 20);
            this.radioButton5.TabIndex = 4;
            this.radioButton5.TabStop = true;
            this.radioButton5.Text = "Tất cả";
            this.radioButton5.UseVisualStyleBackColor = true;
            // 
            // radioButton4
            // 
            this.radioButton4.AutoSize = true;
            this.radioButton4.Location = new System.Drawing.Point(122, 36);
            this.radioButton4.Margin = new System.Windows.Forms.Padding(2);
            this.radioButton4.Name = "radioButton4";
            this.radioButton4.Size = new System.Drawing.Size(72, 20);
            this.radioButton4.TabIndex = 3;
            this.radioButton4.TabStop = true;
            this.radioButton4.Text = "Tự luận";
            this.radioButton4.UseVisualStyleBackColor = true;
            // 
            // radioButton3
            // 
            this.radioButton3.AutoSize = true;
            this.radioButton3.Location = new System.Drawing.Point(122, 11);
            this.radioButton3.Margin = new System.Windows.Forms.Padding(2);
            this.radioButton3.Name = "radioButton3";
            this.radioButton3.Size = new System.Drawing.Size(99, 20);
            this.radioButton3.TabIndex = 2;
            this.radioButton3.TabStop = true;
            this.radioButton3.Text = "Trả lời ngắn";
            this.radioButton3.UseVisualStyleBackColor = true;
            // 
            // radioButton2
            // 
            this.radioButton2.AutoSize = true;
            this.radioButton2.Location = new System.Drawing.Point(8, 36);
            this.radioButton2.Margin = new System.Windows.Forms.Padding(2);
            this.radioButton2.Name = "radioButton2";
            this.radioButton2.Size = new System.Drawing.Size(83, 20);
            this.radioButton2.TabIndex = 1;
            this.radioButton2.TabStop = true;
            this.radioButton2.Text = "Đúng-Sai";
            this.radioButton2.UseVisualStyleBackColor = true;
            // 
            // radioButton1
            // 
            this.radioButton1.AutoSize = true;
            this.radioButton1.Location = new System.Drawing.Point(8, 10);
            this.radioButton1.Margin = new System.Windows.Forms.Padding(2);
            this.radioButton1.Name = "radioButton1";
            this.radioButton1.Size = new System.Drawing.Size(103, 20);
            this.radioButton1.TabIndex = 0;
            this.radioButton1.TabStop = true;
            this.radioButton1.Text = "Trắc nghiệm";
            this.radioButton1.UseVisualStyleBackColor = true;
            // 
            // tabPage2
            // 
            this.tabPage2.BackColor = System.Drawing.Color.AliceBlue;
            this.tabPage2.Controls.Add(this.butt_xoa);
            this.tabPage2.Controls.Add(this.panel2);
            this.tabPage2.Controls.Add(this.butt_GanNL);
            this.tabPage2.Location = new System.Drawing.Point(4, 25);
            this.tabPage2.Margin = new System.Windows.Forms.Padding(2);
            this.tabPage2.Name = "tabPage2";
            this.tabPage2.Padding = new System.Windows.Forms.Padding(2);
            this.tabPage2.Size = new System.Drawing.Size(393, 249);
            this.tabPage2.TabIndex = 1;
            this.tabPage2.Text = "Năng lực - Nguồn";
            // 
            // butt_xoa
            // 
            this.butt_xoa.Font = new System.Drawing.Font("Microsoft Sans Serif", 7.8F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.butt_xoa.Image = global::IDCollectorAddIn.Properties.Resources.remove_22;
            this.butt_xoa.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.butt_xoa.Location = new System.Drawing.Point(204, 207);
            this.butt_xoa.Name = "butt_xoa";
            this.butt_xoa.Size = new System.Drawing.Size(66, 28);
            this.butt_xoa.TabIndex = 8;
            this.butt_xoa.Text = "Xóa";
            this.butt_xoa.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            this.butt_xoa.UseVisualStyleBackColor = true;
            this.butt_xoa.Click += new System.EventHandler(this.butt_xoa_Click);
            // 
            // panel2
            // 
            this.panel2.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
            this.panel2.Controls.Add(this.cboDohay);
            this.panel2.Controls.Add(this.label8);
            this.panel2.Controls.Add(this.cboNguon);
            this.panel2.Controls.Add(this.label7);
            this.panel2.Controls.Add(this.cboNL);
            this.panel2.Controls.Add(this.tBNangluc);
            this.panel2.Controls.Add(this.label6);
            this.panel2.Location = new System.Drawing.Point(8, 8);
            this.panel2.Margin = new System.Windows.Forms.Padding(2);
            this.panel2.Name = "panel2";
            this.panel2.Size = new System.Drawing.Size(380, 195);
            this.panel2.TabIndex = 7;
            // 
            // cboDohay
            // 
            this.cboDohay.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
            this.cboDohay.FormattingEnabled = true;
            this.cboDohay.Location = new System.Drawing.Point(76, 6);
            this.cboDohay.Margin = new System.Windows.Forms.Padding(2);
            this.cboDohay.Name = "cboDohay";
            this.cboDohay.Size = new System.Drawing.Size(148, 24);
            this.cboDohay.TabIndex = 29;
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Location = new System.Drawing.Point(4, 9);
            this.label8.Margin = new System.Windows.Forms.Padding(2, 0, 2, 0);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(49, 16);
            this.label8.TabIndex = 28;
            this.label8.Text = "Độ hay";
            // 
            // cboNguon
            // 
            this.cboNguon.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
            this.cboNguon.FormattingEnabled = true;
            this.cboNguon.Location = new System.Drawing.Point(76, 36);
            this.cboNguon.Margin = new System.Windows.Forms.Padding(2);
            this.cboNguon.Name = "cboNguon";
            this.cboNguon.Size = new System.Drawing.Size(302, 24);
            this.cboNguon.TabIndex = 27;
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Location = new System.Drawing.Point(2, 39);
            this.label7.Margin = new System.Windows.Forms.Padding(2, 0, 2, 0);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(50, 16);
            this.label7.TabIndex = 26;
            this.label7.Text = "Nguồn ";
            // 
            // cboNL
            // 
            this.cboNL.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
            this.cboNL.FormattingEnabled = true;
            this.cboNL.Location = new System.Drawing.Point(76, 66);
            this.cboNL.Margin = new System.Windows.Forms.Padding(2);
            this.cboNL.Name = "cboNL";
            this.cboNL.Size = new System.Drawing.Size(302, 24);
            this.cboNL.TabIndex = 25;
            // 
            // tBNangluc
            // 
            this.tBNangluc.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
            this.tBNangluc.BackColor = System.Drawing.Color.AliceBlue;
            this.tBNangluc.BorderStyle = System.Windows.Forms.BorderStyle.None;
            this.tBNangluc.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.tBNangluc.ForeColor = System.Drawing.Color.Blue;
            this.tBNangluc.Location = new System.Drawing.Point(8, 98);
            this.tBNangluc.Margin = new System.Windows.Forms.Padding(6);
            this.tBNangluc.Multiline = true;
            this.tBNangluc.Name = "tBNangluc";
            this.tBNangluc.Size = new System.Drawing.Size(368, 91);
            this.tBNangluc.TabIndex = 24;
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Location = new System.Drawing.Point(2, 69);
            this.label6.Margin = new System.Windows.Forms.Padding(2, 0, 2, 0);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(60, 16);
            this.label6.TabIndex = 23;
            this.label6.Text = "Năng lực";
            // 
            // butt_GanNL
            // 
            this.butt_GanNL.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
            this.butt_GanNL.Font = new System.Drawing.Font("Microsoft Sans Serif", 7.8F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.butt_GanNL.Image = global::IDCollectorAddIn.Properties.Resources.save_22;
            this.butt_GanNL.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.butt_GanNL.Location = new System.Drawing.Point(84, 207);
            this.butt_GanNL.Margin = new System.Windows.Forms.Padding(2);
            this.butt_GanNL.Name = "butt_GanNL";
            this.butt_GanNL.Size = new System.Drawing.Size(68, 28);
            this.butt_GanNL.TabIndex = 6;
            this.butt_GanNL.Text = "Lưu";
            this.butt_GanNL.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            this.butt_GanNL.UseVisualStyleBackColor = true;
            this.butt_GanNL.Click += new System.EventHandler(this.butt_GanNL_Click);
            // 
            // tabPage3
            // 
            this.tabPage3.Controls.Add(this.butt_Delete);
            this.tabPage3.Controls.Add(this.panel3);
            this.tabPage3.Controls.Add(this.butt_find);
            this.tabPage3.Controls.Add(this.rtbProblem);
            this.tabPage3.Location = new System.Drawing.Point(4, 25);
            this.tabPage3.Margin = new System.Windows.Forms.Padding(2);
            this.tabPage3.Name = "tabPage3";
            this.tabPage3.Padding = new System.Windows.Forms.Padding(2);
            this.tabPage3.Size = new System.Drawing.Size(393, 249);
            this.tabPage3.TabIndex = 2;
            this.tabPage3.Text = "Tìm kiếm";
            this.tabPage3.UseVisualStyleBackColor = true;
            // 
            // butt_Delete
            // 
            this.butt_Delete.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Right)));
            this.butt_Delete.Font = new System.Drawing.Font("Microsoft Sans Serif", 7.8F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.butt_Delete.Image = global::IDCollectorAddIn.Properties.Resources.remove_22;
            this.butt_Delete.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.butt_Delete.Location = new System.Drawing.Point(307, 216);
            this.butt_Delete.Name = "butt_Delete";
            this.butt_Delete.Size = new System.Drawing.Size(77, 28);
            this.butt_Delete.TabIndex = 4;
            this.butt_Delete.Text = "Xóa";
            this.butt_Delete.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            this.butt_Delete.UseVisualStyleBackColor = true;
            // 
            // panel3
            // 
            this.panel3.Controls.Add(this.chkBox2);
            this.panel3.Controls.Add(this.chkBox1);
            this.panel3.Controls.Add(this.button4);
            this.panel3.Controls.Add(this.button3);
            this.panel3.Location = new System.Drawing.Point(5, 183);
            this.panel3.Name = "panel3";
            this.panel3.Size = new System.Drawing.Size(278, 61);
            this.panel3.TabIndex = 3;
            // 
            // chkBox2
            // 
            this.chkBox2.Checked = true;
            this.chkBox2.CheckState = System.Windows.Forms.CheckState.Checked;
            this.chkBox2.Location = new System.Drawing.Point(51, 35);
            this.chkBox2.Name = "chkBox2";
            this.chkBox2.Size = new System.Drawing.Size(190, 20);
            this.chkBox2.TabIndex = 4;
            this.chkBox2.Text = "So khớp Text và MathType";
            this.chkBox2.UseVisualStyleBackColor = true;
            // 
            // chkBox1
            // 
            this.chkBox1.Checked = true;
            this.chkBox1.CheckState = System.Windows.Forms.CheckState.Checked;
            this.chkBox1.Location = new System.Drawing.Point(51, 7);
            this.chkBox1.Name = "chkBox1";
            this.chkBox1.Size = new System.Drawing.Size(208, 20);
            this.chkBox1.TabIndex = 3;
            this.chkBox1.Text = "Tìm trên các câu cùng Chương";
            this.chkBox1.UseVisualStyleBackColor = true;
            // 
            // button4
            // 
            this.button4.Font = new System.Drawing.Font("Microsoft Sans Serif", 10.2F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button4.Location = new System.Drawing.Point(3, 31);
            this.button4.Name = "button4";
            this.button4.Size = new System.Drawing.Size(28, 27);
            this.button4.TabIndex = 1;
            this.button4.Text = "-";
            this.button4.UseVisualStyleBackColor = true;
            this.button4.Click += new System.EventHandler(this.button4_Click);
            // 
            // button3
            // 
            this.button3.Font = new System.Drawing.Font("Microsoft Sans Serif", 10.2F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button3.Location = new System.Drawing.Point(3, 3);
            this.button3.Name = "button3";
            this.button3.Size = new System.Drawing.Size(28, 27);
            this.button3.TabIndex = 0;
            this.button3.Text = "+";
            this.button3.UseVisualStyleBackColor = true;
            this.button3.Click += new System.EventHandler(this.button3_Click);
            // 
            // butt_find
            // 
            this.butt_find.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Right)));
            this.butt_find.Font = new System.Drawing.Font("Microsoft Sans Serif", 7.8F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.butt_find.Image = global::IDCollectorAddIn.Properties.Resources.Search22;
            this.butt_find.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.butt_find.Location = new System.Drawing.Point(307, 184);
            this.butt_find.Name = "butt_find";
            this.butt_find.Size = new System.Drawing.Size(77, 28);
            this.butt_find.TabIndex = 1;
            this.butt_find.Text = "Tìm";
            this.butt_find.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            this.butt_find.UseVisualStyleBackColor = true;
            this.butt_find.Click += new System.EventHandler(this.butt_find_Click);
            // 
            // rtbProblem
            // 
            this.rtbProblem.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
            this.rtbProblem.Location = new System.Drawing.Point(4, 4);
            this.rtbProblem.Margin = new System.Windows.Forms.Padding(2);
            this.rtbProblem.Name = "rtbProblem";
            this.rtbProblem.Size = new System.Drawing.Size(380, 174);
            this.rtbProblem.TabIndex = 0;
            this.rtbProblem.Text = "";
            // 
            // dtvProblem
            // 
            this.dtvProblem.AllowUserToAddRows = false;
            this.dtvProblem.AllowUserToDeleteRows = false;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 7.8F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.dtvProblem.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.dtvProblem.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dtvProblem.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.Col_selected,
            this.Col_IDText,
            this.nangluc,
            this.rating});
            this.dtvProblem.Dock = System.Windows.Forms.DockStyle.Fill;
            this.dtvProblem.Location = new System.Drawing.Point(0, 0);
            this.dtvProblem.Margin = new System.Windows.Forms.Padding(2);
            this.dtvProblem.Name = "dtvProblem";
            this.dtvProblem.RowHeadersWidth = 51;
            this.dtvProblem.RowTemplate.DefaultCellStyle.BackColor = System.Drawing.Color.PaleTurquoise;
            this.dtvProblem.RowTemplate.Height = 24;
            this.dtvProblem.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.CellSelect;
            this.dtvProblem.Size = new System.Drawing.Size(401, 390);
            this.dtvProblem.TabIndex = 2;
            this.dtvProblem.CellClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.dtvProblem_CellClick);
            // 
            // Col_selected
            // 
            this.Col_selected.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.ColumnHeader;
            this.Col_selected.DataPropertyName = "selected";
            this.Col_selected.HeaderText = "Chọn";
            this.Col_selected.MinimumWidth = 6;
            this.Col_selected.Name = "Col_selected";
            this.Col_selected.Width = 44;
            // 
            // Col_IDText
            // 
            this.Col_IDText.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.Fill;
            this.Col_IDText.DataPropertyName = "IDText";
            dataGridViewCellStyle2.Font = new System.Drawing.Font("Microsoft Sans Serif", 7.8F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Col_IDText.DefaultCellStyle = dataGridViewCellStyle2;
            this.Col_IDText.FillWeight = 140F;
            this.Col_IDText.HeaderText = "ID";
            this.Col_IDText.MinimumWidth = 6;
            this.Col_IDText.Name = "Col_IDText";
            // 
            // nangluc
            // 
            this.nangluc.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.Fill;
            this.nangluc.DataPropertyName = "nangluc";
            dataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            this.nangluc.DefaultCellStyle = dataGridViewCellStyle3;
            this.nangluc.HeaderText = "Năng lực";
            this.nangluc.MinimumWidth = 6;
            this.nangluc.Name = "nangluc";
            // 
            // rating
            // 
            this.rating.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.Fill;
            this.rating.DataPropertyName = "rating";
            dataGridViewCellStyle4.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            this.rating.DefaultCellStyle = dataGridViewCellStyle4;
            this.rating.HeaderText = "Độ hay";
            this.rating.MinimumWidth = 6;
            this.rating.Name = "rating";
            // 
            // FormVSTO
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(120F, 120F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Dpi;
            this.Controls.Add(this.splitContainer1);
            this.Margin = new System.Windows.Forms.Padding(2);
            this.Name = "FormVSTO";
            this.Size = new System.Drawing.Size(401, 672);
            this.splitContainer1.Panel1.ResumeLayout(false);
            this.splitContainer1.Panel2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.splitContainer1)).EndInit();
            this.splitContainer1.ResumeLayout(false);
            this.tabControl1.ResumeLayout(false);
            this.tabPage1.ResumeLayout(false);
            this.panel1.ResumeLayout(false);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.tabPage2.ResumeLayout(false);
            this.panel2.ResumeLayout(false);
            this.panel2.PerformLayout();
            this.tabPage3.ResumeLayout(false);
            this.panel3.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.dtvProblem)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.SplitContainer splitContainer1;
        private System.Windows.Forms.TabPage tabPage1;
        private System.Windows.Forms.Button butt_GanNL;
        private System.Windows.Forms.ComboBox cboHinhthuc;
        internal System.Windows.Forms.Button butt_GanID;
        private System.Windows.Forms.ComboBox cboChuong;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.ComboBox cboMucdo;
        private System.Windows.Forms.ComboBox cboDang;
        private System.Windows.Forms.ComboBox cboBai;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.ComboBox cboLop;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.RadioButton radioButton6;
        private System.Windows.Forms.RadioButton radioButton5;
        private System.Windows.Forms.RadioButton radioButton4;
        private System.Windows.Forms.RadioButton radioButton3;
        private System.Windows.Forms.RadioButton radioButton2;
        private System.Windows.Forms.RadioButton radioButton1;
        internal System.Windows.Forms.Panel panel2;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.Label label7;
        internal System.Windows.Forms.TextBox tBNangluc;
        private System.Windows.Forms.Label label6;
        internal System.Windows.Forms.TabPage tabPage2;
        internal System.Windows.Forms.RichTextBox rtbProblem;
        private System.Windows.Forms.Button button4;
        private System.Windows.Forms.Button button3;
        private System.Windows.Forms.DataGridViewCheckBoxColumn Col_selected;
        private System.Windows.Forms.DataGridViewTextBoxColumn Col_IDText;
        private System.Windows.Forms.DataGridViewTextBoxColumn nangluc;
        private System.Windows.Forms.DataGridViewTextBoxColumn rating;
        private System.Windows.Forms.Button butt_xoa;
        internal System.Windows.Forms.TabPage tabPage3;
        private System.Windows.Forms.Button butt_Delete;
        private System.Windows.Forms.Button butt_find;
        internal System.Windows.Forms.Panel panel3;
        internal System.Windows.Forms.CheckBox chkBox2;
        internal System.Windows.Forms.CheckBox chkBox1;
        private System.Windows.Forms.ComboBox cboDohay;
        private System.Windows.Forms.ComboBox cboNguon;
        private System.Windows.Forms.ComboBox cboNL;
        private System.Windows.Forms.TabControl tabControl1;
        private System.Windows.Forms.Panel panel1;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.DataGridView dtvProblem;
    }
}
