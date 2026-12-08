namespace IDCollectorAddIn
{
    partial class Ribbon1 : Microsoft.Office.Tools.Ribbon.RibbonBase
    {
        /// <summary>
        /// Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        public Ribbon1()
            : base(Globals.Factory.GetRibbonFactory())
        {
            InitializeComponent();
        }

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
            Microsoft.Office.Tools.Ribbon.RibbonDropDownItem ribbonDropDownItemImpl1 = this.Factory.CreateRibbonDropDownItem();
            Microsoft.Office.Tools.Ribbon.RibbonDropDownItem ribbonDropDownItemImpl2 = this.Factory.CreateRibbonDropDownItem();
            this.tab1 = this.Factory.CreateRibbonTab();
            this.group1 = this.Factory.CreateRibbonGroup();
            this.tab2 = this.Factory.CreateRibbonTab();
            this.group_CSDL = this.Factory.CreateRibbonGroup();
            this.butt_Taobang = this.Factory.CreateRibbonButton();
            this.drD_Select = this.Factory.CreateRibbonDropDown();
            this.butt_MakeID = this.Factory.CreateRibbonButton();
            this.ckBox_giamsat = this.Factory.CreateRibbonCheckBox();
            this.butt_Filter1 = this.Factory.CreateRibbonButton();
            this.butt_Filter2 = this.Factory.CreateRibbonButton();
            this.butt_RemFilter = this.Factory.CreateRibbonButton();
            this.butt_add = this.Factory.CreateRibbonButton();
            this.butt_sort = this.Factory.CreateRibbonButton();
            this.butt_delete = this.Factory.CreateRibbonButton();
            this.group3 = this.Factory.CreateRibbonGroup();
            this.butt_Gentask1 = this.Factory.CreateRibbonButton();
            this.buttGentask2 = this.Factory.CreateRibbonButton();
            this.buttFind = this.Factory.CreateRibbonButton();
            this.group4 = this.Factory.CreateRibbonGroup();
            this.butt_tronde = this.Factory.CreateRibbonButton();
            this.butt_format = this.Factory.CreateRibbonButton();
            this.butt_split = this.Factory.CreateRibbonButton();
            this.butt_merge = this.Factory.CreateRibbonButton();
            this.group5 = this.Factory.CreateRibbonGroup();
            this.button5 = this.Factory.CreateRibbonButton();
            this.button6 = this.Factory.CreateRibbonButton();
            this.button7 = this.Factory.CreateRibbonButton();
            this.tab1.SuspendLayout();
            this.tab2.SuspendLayout();
            this.group_CSDL.SuspendLayout();
            this.group3.SuspendLayout();
            this.group4.SuspendLayout();
            this.group5.SuspendLayout();
            this.SuspendLayout();
            // 
            // tab1
            // 
            this.tab1.ControlId.ControlIdType = Microsoft.Office.Tools.Ribbon.RibbonControlIdType.Office;
            this.tab1.Groups.Add(this.group1);
            this.tab1.Label = "TabAddIns";
            this.tab1.Name = "tab1";
            // 
            // group1
            // 
            this.group1.Label = "group1";
            this.group1.Name = "group1";
            // 
            // tab2
            // 
            this.tab2.Groups.Add(this.group_CSDL);
            this.tab2.Groups.Add(this.group3);
            this.tab2.Groups.Add(this.group4);
            this.tab2.Groups.Add(this.group5);
            this.tab2.KeyTip = "[";
            this.tab2.Label = "IDCollector";
            this.tab2.Name = "tab2";
            // 
            // group_CSDL
            // 
            this.group_CSDL.Items.Add(this.butt_Taobang);
            this.group_CSDL.Items.Add(this.drD_Select);
            this.group_CSDL.Items.Add(this.butt_MakeID);
            this.group_CSDL.Items.Add(this.ckBox_giamsat);
            this.group_CSDL.Items.Add(this.butt_Filter1);
            this.group_CSDL.Items.Add(this.butt_Filter2);
            this.group_CSDL.Items.Add(this.butt_RemFilter);
            this.group_CSDL.Items.Add(this.butt_add);
            this.group_CSDL.Items.Add(this.butt_sort);
            this.group_CSDL.Items.Add(this.butt_delete);
            this.group_CSDL.Label = "Cơ sở dữ liệu";
            this.group_CSDL.Name = "group_CSDL";
            // 
            // butt_Taobang
            // 
            this.butt_Taobang.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.butt_Taobang.Image = global::IDCollectorAddIn.Properties.Resources.VscodeIconsFileTypePddlHappenings;
            this.butt_Taobang.Label = "Tạo bảng";
            this.butt_Taobang.Name = "butt_Taobang";
            this.butt_Taobang.ShowImage = true;
            this.butt_Taobang.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.butt_Taobang_Click);
            // 
            // drD_Select
            // 
            ribbonDropDownItemImpl1.Label = "ID mặc định";
            ribbonDropDownItemImpl2.Label = "Câu <n>";
            this.drD_Select.Items.Add(ribbonDropDownItemImpl1);
            this.drD_Select.Items.Add(ribbonDropDownItemImpl2);
            this.drD_Select.Label = "Chọn ID";
            this.drD_Select.Name = "drD_Select";
            // 
            // butt_MakeID
            // 
            this.butt_MakeID.KeyTip = "I";
            this.butt_MakeID.Label = "Chuyển đổi Text - ID";
            this.butt_MakeID.Name = "butt_MakeID";
            this.butt_MakeID.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.button1_Click);
            // 
            // ckBox_giamsat
            // 
            this.ckBox_giamsat.Label = "Giám sát con trỏ";
            this.ckBox_giamsat.Name = "ckBox_giamsat";
            // 
            // butt_Filter1
            // 
            this.butt_Filter1.Image = global::IDCollectorAddIn.Properties.Resources.FlatColorIconsFilledFilter;
            this.butt_Filter1.Label = "Lọc theo ID";
            this.butt_Filter1.Name = "butt_Filter1";
            this.butt_Filter1.ShowImage = true;
            this.butt_Filter1.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.butt_Filter1_Click);
            // 
            // butt_Filter2
            // 
            this.butt_Filter2.Enabled = false;
            this.butt_Filter2.Image = global::IDCollectorAddIn.Properties.Resources.FlatColorIconsKey;
            this.butt_Filter2.Label = "Lọc theo tùy chọn";
            this.butt_Filter2.Name = "butt_Filter2";
            this.butt_Filter2.ShowImage = true;
            // 
            // butt_RemFilter
            // 
            this.butt_RemFilter.Image = global::IDCollectorAddIn.Properties.Resources.FlatColorIconsClearFilters;
            this.butt_RemFilter.Label = "Loại bỏ bộ lọc";
            this.butt_RemFilter.Name = "butt_RemFilter";
            this.butt_RemFilter.ShowImage = true;
            this.butt_RemFilter.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.butt_RemFilter_Click);
            // 
            // butt_add
            // 
            this.butt_add.Image = global::IDCollectorAddIn.Properties.Resources.save_22;
            this.butt_add.Label = "Lưu vào CSDL khác";
            this.butt_add.Name = "butt_add";
            this.butt_add.ShowImage = true;
            this.butt_add.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.butt_add_Click);
            // 
            // butt_sort
            // 
            this.butt_sort.Image = global::IDCollectorAddIn.Properties.Resources.Sort24;
            this.butt_sort.Label = "Sắp xếp theo ID";
            this.butt_sort.Name = "butt_sort";
            this.butt_sort.ShowImage = true;
            // 
            // butt_delete
            // 
            this.butt_delete.Image = global::IDCollectorAddIn.Properties.Resources.Delete22;
            this.butt_delete.Label = "Xóa câu";
            this.butt_delete.Name = "butt_delete";
            this.butt_delete.ShowImage = true;
            this.butt_delete.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.butt_delete_Click);
            // 
            // group3
            // 
            this.group3.Items.Add(this.butt_Gentask1);
            this.group3.Items.Add(this.buttGentask2);
            this.group3.Items.Add(this.buttFind);
            this.group3.Label = "Tạo đề";
            this.group3.Name = "group3";
            // 
            // butt_Gentask1
            // 
            this.butt_Gentask1.Image = global::IDCollectorAddIn.Properties.Resources.FluentColorDrafts16;
            this.butt_Gentask1.Label = "Tạo đề từ câu đã chọn";
            this.butt_Gentask1.Name = "butt_Gentask1";
            this.butt_Gentask1.ShowImage = true;
            this.butt_Gentask1.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.butt_Gentask1_Click);
            // 
            // buttGentask2
            // 
            this.buttGentask2.Image = global::IDCollectorAddIn.Properties.Resources.FluentColorEdit16;
            this.buttGentask2.Label = "Tạo đề ngẫu nhiên";
            this.buttGentask2.Name = "buttGentask2";
            this.buttGentask2.ShowImage = true;
            // 
            // buttFind
            // 
            this.buttFind.Label = "Tìm kiếm";
            this.buttFind.Name = "buttFind";
            this.buttFind.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.buttFind_Click);
            // 
            // group4
            // 
            this.group4.Items.Add(this.butt_tronde);
            this.group4.Items.Add(this.butt_format);
            this.group4.Items.Add(this.butt_split);
            this.group4.Items.Add(this.butt_merge);
            this.group4.Label = "Công cụ trên 1 đề hoàn chỉnh";
            this.group4.Name = "group4";
            // 
            // butt_tronde
            // 
            this.butt_tronde.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
            this.butt_tronde.Image = global::IDCollectorAddIn.Properties.Resources.FluentColorApprovalsApp16;
            this.butt_tronde.Label = "Trộn đề";
            this.butt_tronde.Name = "butt_tronde";
            this.butt_tronde.ShowImage = true;
            this.butt_tronde.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.butt_tronde_Click);
            // 
            // butt_format
            // 
            this.butt_format.Label = "Chuẩn hóa định dạng đề";
            this.butt_format.Name = "butt_format";
            this.butt_format.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.butt_format_Click);
            // 
            // butt_split
            // 
            this.butt_split.Image = global::IDCollectorAddIn.Properties.Resources.FlatColorIconsLeftDown2;
            this.butt_split.Label = "Tách đáp án, lời giải";
            this.butt_split.Name = "butt_split";
            this.butt_split.ShowImage = true;
            // 
            // butt_merge
            // 
            this.butt_merge.Image = global::IDCollectorAddIn.Properties.Resources.FlatColorIconsRightUp2;
            this.butt_merge.Label = "Ghép đáp án, lời giải";
            this.butt_merge.Name = "butt_merge";
            this.butt_merge.ShowImage = true;
            this.butt_merge.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.butt_merge_Click);
            // 
            // group5
            // 
            this.group5.Items.Add(this.button5);
            this.group5.Items.Add(this.button6);
            this.group5.Items.Add(this.button7);
            this.group5.Label = "Công cụ khác";
            this.group5.Name = "group5";
            // 
            // button5
            // 
            this.button5.Label = "Auto number ->Text";
            this.button5.Name = "button5";
            // 
            // button6
            // 
            this.button6.Label = "MathType hóa";
            this.button6.Name = "button6";
            // 
            // button7
            // 
            this.button7.Label = "Sắp lại thứ tự câu";
            this.button7.Name = "button7";
            // 
            // Ribbon1
            // 
            this.Name = "Ribbon1";
            this.RibbonType = "Microsoft.Word.Document";
            this.Tabs.Add(this.tab1);
            this.Tabs.Add(this.tab2);
            this.tab1.ResumeLayout(false);
            this.tab1.PerformLayout();
            this.tab2.ResumeLayout(false);
            this.tab2.PerformLayout();
            this.group_CSDL.ResumeLayout(false);
            this.group_CSDL.PerformLayout();
            this.group3.ResumeLayout(false);
            this.group3.PerformLayout();
            this.group4.ResumeLayout(false);
            this.group4.PerformLayout();
            this.group5.ResumeLayout(false);
            this.group5.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        internal Microsoft.Office.Tools.Ribbon.RibbonTab tab1;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup group1;
        internal Microsoft.Office.Tools.Ribbon.RibbonTab tab2;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup group_CSDL;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup group3;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup group4;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup group5;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton butt_MakeID;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton butt_Taobang;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton butt_Filter1;
        internal Microsoft.Office.Tools.Ribbon.RibbonDropDown drD_Select;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton butt_Filter2;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton butt_RemFilter;
        internal Microsoft.Office.Tools.Ribbon.RibbonCheckBox ckBox_giamsat;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton butt_Gentask1;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton buttGentask2;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton butt_add;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton butt_sort;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton butt_delete;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton butt_tronde;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton butt_format;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton butt_split;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton butt_merge;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton button5;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton button6;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton button7;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton buttFind;
    }

    partial class ThisRibbonCollection
    {
        internal Ribbon1 Ribbon1
        {
            get { return this.GetRibbon<Ribbon1>(); }
        }
    }
}
