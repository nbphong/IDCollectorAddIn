using DocumentFormat.OpenXml.Wordprocessing;
using IDCollectorAddIn.Properties;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using pss = System.Collections.Generic.KeyValuePair<string, string>;
using Word = Microsoft.Office.Interop.Word;

namespace IDCollectorAddIn.SubFrameworks
{
    /// <summary>
    /// Khởi tạo các sự kiện trên các comboBox C-B-D (chung cho cả FormMain và FormXML) và các sự kiện trên những đối tượng riêng.
    /// </summary>
    internal class InitControls: IDisposable    //Class để tạo lập dữ liệu cho các comboBox và radio Button trên Form
    {
        private bool _isDisposed = false;          // Biến cờ để tránh Dispose nhiều lần
        
        private IFormCommon _formComm;      // Tham chiếu chung cho cả FormVSTO và FormXML                
        private IFormVSTO   _formVsto;    // Tham chiếu riêng cho FormVSTO (nếu có)

        private Dictionary<string, List<KeyValuePair<string, string>>> _treeCBD;
        private bool _isUpdating = false;

        public InitControls(IFormCommon formView)
        {
            _formComm = formView ?? throw new ArgumentNullException(nameof(formView));
            _formVsto = formView as IFormVSTO; // Tự động nhận diện nếu Form truyền vào là FormVSTO
            BuildCboCBD();
            
            if (_formVsto?.RadioButts != null && _formVsto.RadioButts != null)   // Đăng ký sự kiện an toàn cho RadioButton của FormVSTO
            {
                foreach (var radio in _formVsto.RadioButts)
                {
                    if (radio == null) continue;
                    radio.Click -= Radio_Click;
                    radio.Click += Radio_Click;
                }
            }            
        }
                        
        private void Radio_Click(object sender, EventArgs e)
        {
            if (_formVsto != null)
            {
                _formVsto.FilterString = _formVsto.FilterString;
            }
        }

        
        #region XỬ LÝ COMBOBOX CASCADING LỚP-CHƯƠNG-BÀI-DẠNG THEO FILE JSON
        public void BuildCboCBD()
        {
            // Đọc chuỗi JSON trực tiếp từ Properties.Resources và dựng cây C-B-D
            string jsonContent = Encoding.UTF8.GetString(Properties.Resources.THPT_Toan);
            if (string.IsNullOrEmpty(jsonContent)) return;            
            _treeCBD = JsonConvert.DeserializeObject<Dictionary<string, List<KeyValuePair<string, string>>>>(jsonContent);
            if (_treeCBD == null) return;

            // 1. Nạp các ComboBox dùng chung (CboCBD)
            if (_formComm.CboCBD != null && _formComm.CboCBD.Count >= 6)
            {
                BindIndependent(_formComm.CboCBD[4], "MUC_NHAN_THUC");
                BindIndependent(_formComm.CboCBD[5], "PHANLOAI");

                // Đăng ký sự kiện khi chọn C-B-D (CboCBD 0..2)
                for (int i = 0; i <= 2; i++)
                {
                    if (_formComm.CboCBD[i] == null) continue;
                    _formComm.CboCBD[i].SelectedIndexChanged -= CBD_SelectedIndexChanged;
                    _formComm.CboCBD[i].SelectedIndexChanged += CBD_SelectedIndexChanged;
                }
            }

            // 2. Nạp các ComboBox mở rộng (chỉ có trên FormVSTO)
            if (_formVsto != null)
            {
                BindIndependent(_formVsto.CboRating, "MUC_HAY");
                BindIndependent(_formVsto.CboNangluc,"NANG_LUC");

                if (_formVsto.CboNangluc != null)
                {
                    _formVsto.CboNangluc.SelectedIndexChanged -= CboNangluc_SelectedIndexChanged;
                    _formVsto.CboNangluc.SelectedIndexChanged += CboNangluc_SelectedIndexChanged;
                }
            }

            BindCascadingLevel(0, "ROOT");  // Mặc định ban đầu sẽ nạp cboCBD[0] (Lớp) từ "ROOT"
        }
        private void CboNangluc_SelectedIndexChanged(object sender, EventArgs e)
        {
            //Ép kiểu SelectedItem thành key-value-pair và lấy giá trị của nó
            _formVsto.TBNangluc.Text = _formVsto.CboNangluc.SelectedItem is pss item ? item.Value  : string.Empty;
        }
        // Hai sự kiện dùng chung cho các ComboBox C-B-D
        private void CBD_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (_isUpdating || _formComm?.CboCBD == null) return;
            var currentCbo = sender as ComboBox;    //1. Lấy comboBox đang được xét. Gọi index là STT của comboBox đó
            if (currentCbo == null) return;
            int index = _formComm.CboCBD.IndexOf(currentCbo);
            if (index < 0 || index >= 3) return;

            /* ---------------------------------------------------------------------------------------------------------------------------------
             * Biến _isUpdating là cờ để chặn sự kiện ảo (hiện tượng lặp vô hạn) gây lag UI. Khi thay đổi dữ liệu của ComboBox bằng lập trình 
             * (chẳng hạn gán DataSource, Clear() hoặc cho SelectedIndex = 0), WinForms sẽ tự động kích hoạt sự kiện SelectedIndexChanged ngay dù ta không click vào.
             * Cụ thể: Khi click ComboBox Lớp-> Sự kiện SelectedIndexChanged chạy -> kiểm tra _isUpdating đang là false -> tiếp tục.
            -> Hàm HandleCascadeChange được gọi và lập tức đặt _isUpdating = true. Kết quả: Nạp được dữ liệu cấp dưới 
            -> Code chạy lệnh cboCBD[1].DataSource = null (nếu ta chọn "") hoặc gán danh sách mới-> Sự kiện SelectedIndexChanged của cboCBD[1] kích hoạt theo.
            -> Vì có if (_isUpdating) return;, hàm xử lý của cboCBD[1] dừng lại ngay lập tức.
            Hoàn tất: Sau khi gán dữ liệu cho ComboBox dưới, đặt lại _isUpdating = false để sẵn sàng đón nhận lượt click tiếp theo của người dùng.
            *--------------------------------------------------------------------------------------------------------------------------------*/
            _isUpdating = true;            
            for (int i = index + 1; i <= 3; i++)        // Xóa sạch dữ liệu các ComboBox cấp dưới
            {
                _formComm.CboCBD[i].DataSource = null;
                _formComm.CboCBD[i].Items.Clear();
            }

            string selectedKey = _formComm.CboCBD[index].SelectedValue?.ToString();  //Lấy key của cbo đang chọn. VD: Lớp 10, chương 1 -> key = "0.1"
            if (!string.IsNullOrEmpty(selectedKey) && index < 3)    // Nếu người dùng chọn dòng có dữ liệu (khác "") thì gán datasource cho cấp dưới
            {
                BindCascadingLevel(index + 1, selectedKey);
            }
            _isUpdating = false;
        }                
        private void BindCascadingLevel(int index, string selectedKey)
        {
            if (_formComm?.CboCBD == null || index >= _formComm.CboCBD.Count) return;
            if (!_treeCBD.ContainsKey(selectedKey)) return;

            var displayList = new List<KeyValuePair<string, string>>(); // Gán dữ liệu cho cboCBD[index] và Chèn 1 dòng rỗng ở cuối 
            displayList.AddRange(_treeCBD[selectedKey]);                // selectedKey = Key của cbo phía trên. VD: Lớp 10, chương 1 -> key = "0.1"
            displayList.Add(new KeyValuePair<string, string>("", ""));
                       
            var cbo = _formComm.CboCBD[index];
            cbo.DataSource = displayList;
            cbo.DisplayMember = "Value";
            cbo.ValueMember = "Key";
            cbo.SelectedIndex = -1; // Mặc định hiển thị dòng rỗng
        }

        private void BindIndependent(ComboBox cbo, string jsonKey)
        {
            if (cbo == null || !_treeCBD.ContainsKey(jsonKey)) return;

            cbo.DataSource = new List<KeyValuePair<string, string>>(_treeCBD[jsonKey]);            
            cbo.DisplayMember = "Value";
            cbo.ValueMember = "Key";
            cbo.SelectedIndex = -1;
        }
        #endregion   

        /**/
        public void CleanUp()
        {
            if (_formComm == null) return;

            // 1. Dọn sự kiện cboCBD (Thêm cb != null để an toàn)
            if (_formComm.CboCBD != null)
                foreach (var cb in _formVsto.CboCBD)
                    if (cb != null) cb.SelectedIndexChanged -= CBD_SelectedIndexChanged;

            
            if (_formVsto != null)
            {
                if (_formVsto.CboNangluc != null)       // 2. Dọn sự kiện cboNangluc
                    _formVsto.CboNangluc.SelectedIndexChanged -= CboNangluc_SelectedIndexChanged;
                if (_formVsto.RadioButts != null)       // 3. Dọn sự kiện radioButts
                    foreach (var radio in _formVsto.RadioButts)
                        if (radio != null) radio.Click -= Radio_Click;
            }
            // 4. Giải phóng cây dữ liệu JSON
            _treeCBD?.Clear();
            _treeCBD = null;

            // 5. Cắt đứt tham chiếu để GC dọn dẹp FormMain
            _formComm = null;
            _formVsto = null;
        }

        public void Dispose()
        {
            if (_isDisposed) return;
            CleanUp();
            _isDisposed = true;
            GC.SuppressFinalize(this);
        }
    }
}
        