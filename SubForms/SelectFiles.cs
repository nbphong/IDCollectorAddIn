using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace IDCollectorAddIn.SubForms
{
    public partial class SelectFiles : Form
    {
        public List<string> Result { get; private set; } = new List<string>();
        public SelectFiles()
        {
            InitializeComponent();
        }

        private void buttSelect_Click(object sender, EventArgs e)
        {
            // 1. Khởi tạo đối tượng OpenFileDialog
            using (OpenFileDialog openFileDialog = new OpenFileDialog())
            {
                // 2. Cấu hình các thuộc tính quan trọng
                openFileDialog.Title = "Chọn các file Word (.docx)"; // Tiêu đề cửa sổ
                openFileDialog.Filter = "Word Documents (*.docx)|*.docx"; // Chỉ hiển thị file .docx
                openFileDialog.Multiselect = true; // Cho phép chọn NHIỀU file cùng lúc
                //openFileDialog.InitialDirectory = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments); // Thư mục mặc định khi mở

                // 3. Hiển thị hộp thoại và kiểm tra xem người dùng có bấm "OK" hay không
                if (openFileDialog.ShowDialog() == DialogResult.OK)
                {
                    // Xóa danh sách cũ hiển thị trên ListBox (nếu có)
                    lstFilePath.Items.Clear();

                    // 4. Lấy mảng các đường dẫn file được chọn thông qua thuộc tính FileNames
                    string[] selectedFiles = openFileDialog.FileNames;

                    // 5. Đưa các đường dẫn vào ListBox để hiển thị cho người dùng
                    foreach (string filePath in selectedFiles)
                    {
                        lstFilePath.Items.Add(filePath);
                    }                    
                }
            }
        }

        private void buttOK_Click(object sender, EventArgs e)
        {
            Result.Clear();

            // Duyệt qua tất cả các item có trong ListBox và ép kiểu về string
            foreach (var item in lstFilePath.Items)
            {
                Result.Add(item.ToString());
            }

            // Đặt DialogResult là OK để Form chính biết người dùng đã xác nhận thành công
            this.DialogResult = DialogResult.OK;
            this.Close();
        }

        private void buttCancel_Click(object sender, EventArgs e)
        {
            this.DialogResult = DialogResult.Cancel;
            this.Close();
        }
    }
}
