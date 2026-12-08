using Microsoft.Office.Tools.Word;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace IDCollectorAddIn
{
    /*Ta có thể dùng kiểu Microsoft.Office.Tools.Word.ContentControl cho ID (khi đó lệnh tạo mới 1 ID sẽ là:
     * vstoDoc.Controls.AddContentControl(currentSelection.Range, "myID", WdContentControlType.wdContentControlText);
     So sánh giữa 2 kiểu này ta dùng prompt: PlainTextContentControl vs ContentControl with WdContentControlType = wdContentControlText*/
    internal class TrackedID: INotifyPropertyChanged, System.IDisposable
    {        
        private Microsoft.Office.Tools.Word.PlainTextContentControl _vstoControl;
        public bool selected {  get; set; }

        private string _IDText;
        public event PropertyChangedEventHandler PropertyChanged;
        public string IDText        // Thuộc tính này sẽ được bind vào DataGridView
        {
            get { return _IDText; }
            set
            {
                if (_IDText != value)
                {
                    _IDText = value;
                    OnPropertyChanged("IDText");
                }
            }
        }
        public string ControlID     // Thuộc tính này để nhận dạng (bind vào cột khác nếu muốn)
        {
            get { return _vstoControl.ID; }
        }
        public string Title         // (Tùy chọn) Lấy tiêu đề của control
        {
            get { return _vstoControl.Title; }
        }

        // Constructor: Nơi phép màu xảy ra
        public TrackedID(Microsoft.Office.Tools.Word.PlainTextContentControl vstoControl)
        {
            _vstoControl = vstoControl;
            // Nếu control là Placeholder (text mặc định) thì _IDText = rỗng ; Nếu không, _IDText là giá trị được ghi trên ID
            _IDText = (_vstoControl.ShowingPlaceholderText?string.Empty:_vstoControl.Range.Text);
            // Tự lắng nghe sự kiện. Nếu người dùng rời khỏi ID, sẽ cập nhật IDText, và do đó tự động kích hoạt OnPropertyChanged
            _vstoControl.Exiting += Control_Exiting;
            _vstoControl.Entering += Control_Entering; ;
        }

        private void Control_Entering(object sender, ContentControlEnteringEventArgs e)
        {
            MessageBox.Show("Now enter");
        }

        // SỰ KIỆN: Khi người dùng rời khỏi control
        private void Control_Exiting(object sender, ContentControlExitingEventArgs e)
        {
            // Cập nhật thuộc tính IDText ; Việc gán giá trị này sẽ tự động kích hoạt OnPropertyChanged            
            if (_vstoControl.ShowingPlaceholderText)
            {
                this.IDText = string.Empty;
            }
            else
            {
                this.IDText = _vstoControl.Range.Text;
            }
        }       
        protected void OnPropertyChanged(string propertyName)
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
        }

        // Dọn dẹp: Hủy đăng ký sự kiện để tránh rò rỉ bộ nhớ
        public void Dispose()
        {
            if (_vstoControl != null)
            {
                _vstoControl.Exiting -= Control_Exiting;
                _vstoControl = null;
            }
        }
    }
}
