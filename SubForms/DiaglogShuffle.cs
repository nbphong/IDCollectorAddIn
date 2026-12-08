using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace IDCollectorAddIn.SubForms
{
    public partial class DiaglogShuffle : Form
    {
        // Dùng Property (PascalCase) thay vì Field (public int...)
        public int MyChoice { get; private set; }
        public int ExamCount;
        public string ExamCode { get; private set; }
        public string SavePath { get; private set; }
        public event EventHandler createTask_Clicked;
        public DiaglogShuffle()
        {
            InitializeComponent();
        }

        private void butt_OK_Click(object sender, EventArgs e)
        {
            if (this.cb_num.SelectedItem == null || string.IsNullOrWhiteSpace(this.tB_Dest.Text)) return;
            
            MyChoice = MyChoice | (1 << 1);
            if (checkBox1.Checked) MyChoice = MyChoice | (1 << 2);
            if (checkBox2.Checked) MyChoice = MyChoice | (1 << 3);
            ExamCode = this.tB_allExamCode.Text;
            int.TryParse(this.cb_num.SelectedItem.ToString(),out ExamCount);            
            SavePath = this.tB_Dest.Text;
            //bit 1 của MyChoice = 1 -> Để luôn thực hiện tách đáp án+ lời giải+tạo bảng đáp án
            //bit 2 của MyChoice = 1: Hoán vị các câu trong mỗi phần, bit 3 của MyChoice = 1: Hoán vị subID
            createTask_Clicked?.Invoke(this, EventArgs.Empty);  // Khi bấm nút "Trộn đề", phát đi tín hiệu là sẽ tạo đề với tham số Choice                                                               
            this.DialogResult = DialogResult.OK;                // Đóng form và trả về trạng thái OK
        }

        private void butt_cancel_Click(object sender, EventArgs e)
        {
            this.DialogResult = DialogResult.Cancel;
            this.Close();
        }

        private void cb_num_SelectedIndexChanged(object sender, EventArgs e)
        {
            int.TryParse(cb_num.SelectedItem.ToString(),out int num);
            if (num == 0)
            {
                this.tB_allExamCode.Text = string.Empty;
                this.butt_dest.Enabled = false;
                this.tB_Dest.Text = string.Empty;
            }
            else
            {
                string S = "";
                for (int i = 0; i < num; i++) S += $"00{i + 1};";
                this.tB_allExamCode.Text = S.Substring(0, S.Length - 1);
                ExamCount = num;
                ExamCode = this.tB_allExamCode.Text;
                this.tB_Dest.Text = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
                this.butt_dest.Enabled = true;
            }                
        }

        private void butt_demau_Click(object sender, EventArgs e)
        {
            MyChoice = MyChoice | (1 << 1); //Khi tạo đề mẫu ta bật bit 1 lên để báo hiệu là có insert tiêu đề đầu của 1 đề thi
            ExamCode = "Đề mẫu";            //các bit 2,3 phụ thuộc vào việc có xáo trộn câu hay không
            ExamCount = 1;
            createTask_Clicked?.Invoke(this, EventArgs.Empty);  // Khi bấm nút "Tạo đề mẫu", phát đi tín hiệu là sẽ tạo đề với tham số Choice
            this.Close();
        }

        private void butt_dest_Click(object sender, EventArgs e)
        {            
            // Sử dụng khối 'using' để tự động giải phóng bộ nhớ sau khi đóng hộp thoại
            using (FolderBrowserDialog folderDialog = new FolderBrowserDialog())
            {                
                folderDialog.Description = "Chọn thư mục để lưu đề hoán vị";
                folderDialog.ShowNewFolderButton = true; // Cho phép người dùng tạo thư mục mới ngay trong hộp thoại

                // 2. Hiển thị hộp thoại và chờ người dùng thao tác
                DialogResult result = folderDialog.ShowDialog();

                // 3. Kiểm tra xem người dùng đã chọn thư mục và bấm nút OK chưa
                if (result == DialogResult.OK && !string.IsNullOrWhiteSpace(folderDialog.SelectedPath))
                {                    
                    SavePath = folderDialog.SelectedPath;// Lấy ra đường dẫn tuyệt đối của thư mục đã chọn
                    this.tB_Dest.Text = SavePath;
                }                
            }
        }

        private void butt_tieude_Click(object sender, EventArgs e)
        {            
            TieudeForm form = new TieudeForm();
            form.Show();
        }
    }
}
