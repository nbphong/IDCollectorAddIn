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
    public partial class ProgressForm : Form, IDisposable
    {
        public ProgressForm()
        {            
            InitializeComponent();
            // 1. Chống nhấp nháy chuẩn WinForms (KHÔNG dùng UserPaint)
            this.DoubleBuffered = true;
            this.Text = "Đọc dữ liệu từ Word";
        }
        /// <summary>
        /// Cập nhật tiến trình theo số lượng (Tự tính %), hỗ trợ thông điệp chi tiết
        /// </summary>
        /// <param name="current">Số mục hiện tại đã xử lý</param>
        /// <param name="total">Tổng số mục cần xử lý</param>
        /// <param name="message">Thông điệp chi tiết (Ví dụ: "Đang đọc câu 15/50...")</param>
        public void UpdateProgress(int current, int total, string message = "")
        {
            if (this.IsDisposed || this.Disposing) return;

            // Tính % an toàn, chặn chia cho 0
            int percentage = 0;
            if (total > 0)
            {
                percentage = (int)((double)current / total * 100);
                if (percentage > 100) percentage = 100;
                if (percentage < 0) percentage = 0;
            }

            // Logic cập nhật UI
            Action updateUI = () =>
            {
                if (this.IsDisposed) return;                
                this.Text = $"Đang xử lý {percentage}%";    // Hiển thị % trên tiêu đề Form đúng ý bạn                
                progressBar1.Maximum = 100;                 // Cập nhật thanh ProgressBar
                progressBar1.Value = percentage;                
                if (!string.IsNullOrEmpty(message))         // Đổi thông điệp trên ProgressForm
                {
                    this.Text = message;
                }               
                this.Refresh();                             // Ép WinForms tự vẽ lại ngay lập tức
                Application.DoEvents();
            };

            // 3. Nếu ở UI Thread thì chạy thẳng, nếu ở Thread nền mới gọi BeginInvoke
            if (this.InvokeRequired)
            {
                this.BeginInvoke(updateUI);
            }
            else
            {
                updateUI();
            }
        }
    }
}
