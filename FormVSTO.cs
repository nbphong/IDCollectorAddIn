using IDCollectorAddIn.SubForms;
using IDCollectorAddIn.SubFrameworks;
using Word = Microsoft.Office.Interop.Word;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Xml.Linq;
namespace IDCollectorAddIn
{    
    public partial class FormVSTO : UserControl, IFormVSTO
    {
        public Microsoft.Office.Tools.CustomTaskPane HostTaskPane { get; set; }   //Biến ghi nhận taskPane chứa form

        // Đặt tên biến private dùng tên chuẩn camelCase (_doc, _filterString)
        private string _filterString;              
        private FrameworksFormVSTO _fwOnForm;
        private InitDataEvents _fwInitDataEvents;
        private InitControls _fwInitControls;       
        private readonly List<ComboBox> _cboCBD;
        private readonly List<ComboBox> _comboBoxes2;
        private readonly List<RadioButton> _radioButts;
        private bool _isDisposed = false;   // Cờ chống Dispose trùng lặp            
        private bool saveState = false;      // Biến lưu trạng thái Saved trước khi dựng List theo Câu <n>
        // =========================================================================
        // CÁC CONTROL ĐƯỢC TRIỂN KHAI THEO MẪU CỦA INTERFACE (Đọc thẳng từ cache, tốc độ cực nhanh)
        // =========================================================================
        public List<ComboBox> CboCBD => _cboCBD;
        public List<ComboBox> ComboBoxes2 => _comboBoxes2;
        public List<RadioButton> RadioButts => _radioButts;
        public ComboBox CboRating => cboDohay;
        public ComboBox CboNguon => cboNguon;
        public ComboBox CboNangluc => cboNL;
        public TextBox TBNangluc => tBNangluc;
        public DataGridView DtvProblem => dtvProblem;
        public RichTextBox RtbProblem => rtbProblem;
        public TabControl TabControl => tabControl1;
        public Button Butt_GanID => butt_GanID;
        public System.Windows.Forms.CheckBox ChkBoxFindOpt1 => chkBox1;
        public System.Windows.Forms.CheckBox ChkBoxFindOpt2 => chkBox2;
        public Word.Document Doc => (HostTaskPane?.Window as Word.Window)?.Document;    //Khi đóng file Word, .Doc trả về null
        public List<Problem> LstProblem { get; set; } = new List<Problem>();
        public BindingList<Problem> GridBinding { get; set; } = new BindingList<Problem>();        
        public string FilterString
        {
            get => _filterString;
            set
            {
                _filterString = value;  //Computed Property: Khi _filterFromRibbon nhận giá trị, sẽ thực hiện lọc ngay                
                ApplyFilter();          //Kiến thức về Computed Property và Stored Property được để trong file Hướng dẫn
            }
        }
        public bool IsDocx => CommonHelper.IsDocx(Doc);

        /*Constructor mặc định: Chỉ cấp phát bộ nhớ & Khởi tạo các Control UI (dtvProblem, CboCBD). Việc chuẩn bị dữ liệu cho chúng được
         dựa và các hàm InitHelper, RefreshData*/
        public FormVSTO()
        {
            InitializeComponent();
            _cboCBD = new List<ComboBox>
            {
                cboLop, cboChuong, cboBai, cboDang, cboMucdo, cboHinhthuc
            };
            _comboBoxes2 = panel2?.Controls.OfType<ComboBox>().OrderBy(x => x.Name).ToList() ?? new List<ComboBox>();
            _radioButts = groupBox1?.Controls.OfType<RadioButton>().OrderBy(x => x.Name).ToList() ?? new List<RadioButton>();
        
            DtvProblem.AutoGenerateColumns = false;
            splitContainer1.SplitterDistance = groupBox1.Height + panel1.Height + 50;
        }
        public void InitHelper()
        {            
            _fwInitControls = new SubFrameworks.InitControls(this);     // Khởi tạo dữ liệu comboBox và RadioButt. 
            _fwOnForm = new FrameworksFormVSTO(this);                   // Khởi tạo các hàm helper
            _fwInitDataEvents = new SubFrameworks.InitDataEvents(this); // Khởi tạo các sự kiện trên Dtv và trên file Word-> Bắt buộc Doc phải khác rỗng            
        }
        public void RefreshData()
        {
            int id = Globals.Ribbons.Ribbon1.drD_Select.SelectedItemIndex;            
            _fwInitDataEvents?.DisableEvents(); // Ngắt sự kiện COM cũ (dành cho Lần 2, Lần 3...). Dọn sạch dữ liệu cũ                                               
            if (LstProblem != null)             // GIẢI PHÓNG BỘ NHỚ CÁC PHẦN TỬ CŨ TRƯỚC KHI CLEAR
            {
                foreach (var p in LstProblem) p?.Dispose();
                LstProblem.Clear();
            }
            GridBinding?.Clear();                     
            
            this.Enabled = false;       // Vô hiệu hóa FormVSTO tạm thời trong lúc đang quét dữ liệu
            try
            {
                using (ProgressForm progressForm = new ProgressForm())
                {
                    progressForm.StartPosition = FormStartPosition.CenterParent;
                    progressForm.Show();
                    if (id == 1)
                    {
                        saveState = Doc.Saved;
                        _fwOnForm.createListCau(progressForm);
                    }
                    
                    else
                        _fwOnForm.createListID(progressForm);
                } // Hết khối using, ProgressForm tự động Close và Dispose

                // Cập nhật lên DataGridView                
                _fwOnForm.UpdateView(LstProblem, GridBinding);
                dtvProblem.DataSource = GridBinding;
            }
            finally
            {                
                this.Enabled = true;        // Mở lại Form và bật lại Event
                _fwInitDataEvents?.EnableEvents();
            }                        
        }
        
        private void dtvProblem_CellClick(object sender, DataGridViewCellEventArgs e)
        {                        
            _fwOnForm.dtv_CellClick(e);
        }
        private void butt_GanID_Click(object sender, EventArgs e)
        {
            _fwOnForm.butt_GanID_Click(sender, e);
        }
        private void ApplyFilter()
        {
            // 1. Dùng IEnumerable để tận dụng "Thực thi trễ" của LINQ (Chưa tốn RAM tạo mảng vội). Luôn bắt đầu từ dữ liệu gốc là List LstProblem
            IEnumerable<Problem> query = LstProblem;                     
            if (!string.IsNullOrEmpty(_filterString))   // 1. Áp dụng điều kiện từ Ribbon (nếu có)
            {
                // THỦ THUẬT: Khởi tạo Regex ở ngoài vòng lặp truy vấn 1 lần duy nhất! Nếu ta dùng hàm tĩnh Regex.Match(text, key) hoặc Regex.Replace(...)
                // bên trong hàm Where, với mỗi một đối tượng Problems, .NET sẽ phải "dịch" lại chuỗi pattern của bạn thành cỗ máy Regex một lần.
                // Nếu có 1.000 câu hỏi -> .NET phải build engine Regex 2.000 lần.Việc này tốn CPU khủng khiếp.
                Regex cleanIdRegex = new Regex(@"[^0-9.]");         //Regex này dùng để xóa các kí tự không thuộc về 1 ID chẳng hạn [1.1.1.1.1] -> 1.1.1.1.1; [#TLN 1.1.1.1.1] ->1.1.1.1.1
                Regex keyRegex = new Regex(_filterString);          //Regex này để kiểm tra 1 ID có khớp với pattern _filterString không
                Regex subIdRegex = new Regex(@"\[" + _filterString + @"\]");    //Các SubID được lưu trong Tag và bao bởi cặp [], do đó phải thêm vào pattern

                string key = _filterString;
                query = query.Where(p =>
                {
                    if (p.IDText == null) return false;
                    if (p.type == 1)    //Kiểm tra SubID trước(Tận dụng Short-circuit logic để thoát sớm nếu đúng)
                    {
                        string subIdText = p.valueOf("SubID");
                        if (subIdText != null && subIdRegex.IsMatch(subIdText)) //Nếu SubID của câu ĐS khớp với pattern như key thì trả về true và thoát luôn
                            return true;
                    }
                    // Kiểm tra ID chính (Tốn tài nguyên hơn do phải Replace)
                    string cleanText = cleanIdRegex.Replace(p.IDText, "");      //Xóa các kí tự không thuộc về 1 ID chẳng hạn [1.1.1.1.1] -> 1.1.1.1.1; [#TLN 1.1.1.1.1] ->1.1.1.1.1
                    return keyRegex.IsMatch(cleanText);
                });
            }
            // Xử lý Lọc theo Radio Buttons
            // 2. Áp dụng điều kiện từ các radio button-Mặc định nếu ấn nút Lọc từ Ribbon thì radiobutts[4] (Tất cả) được chọn 
            int type = RadioButts.FindIndex(p => p.Checked);
            if (type >= 0 && type <= 3) query = query.Where(p => p.type == type);
            if (type == 5) query = LstProblem.Where(p => p.selected == true);
            
            // 3. CHỐT HẠ: Lúc này LINQ mới thực sự chạy 1 lèo qua các bộ lọc và tạo List 1 lần duy nhất.
            List<Problem> data = query.ToList();

            _fwOnForm.UpdateView(data, GridBinding);    // Cập nhật UI
        }
        private void button1_Click_1(object sender, EventArgs e)
        {            
                        
        }

        #region CÁC NÚT BẤM TRÊN TABPAGE2, TABPAGE3
        private void butt_GanNL_Click(object sender, EventArgs e)
        {
            _fwOnForm.butt_GanNguon_Click(sender,e);            
        }
        private void butt_xoa_Click(object sender, EventArgs e)
        {
            _fwOnForm.butt_XoaNguon_Click(sender, e);
        }

        private void butt_find_Click(object sender, EventArgs e)
        {
            _fwOnForm.butt_find_Click(sender,e);            
        }
        private void button3_Click(object sender, EventArgs e)
        {
            if (rtbProblem.ZoomFactor > 1.1f) return;
            rtbProblem.ZoomFactor += 0.05f;
           
        }
        private void button4_Click(object sender, EventArgs e)
        {
            if (rtbProblem.ZoomFactor < 0.65f) return;
            rtbProblem.ZoomFactor -= 0.05f;            
        }

        #endregion TABPAGE2, TABPAGE3

        // --- Hàm 1: Dọn dẹp ContentControl được sinh ra khi lập danh sách theo Câu<n>. Cái này được dùng trước khi đóng file Word---
        public void ClearTempContentControls()
        {
            Word.Document currentDoc = null;            
            try
            {
                currentDoc = this.Doc;
                if (currentDoc == null) return;
                this.SuspendLayout();
                if (dtvProblem != null && !dtvProblem.IsDisposed) dtvProblem.Visible = false;
                
                Word.ContentControls ccs = currentDoc.ContentControls;
                if (ccs == null) return;                
                for (int i = ccs.Count; i >= 1; i--)
                {
                    Word.ContentControl cc = null;
                    try
                    {
                        cc = ccs[i];
                        if (cc == null) continue;

                        // Kiểm tra Tag trước (Short-circuit). Chỉ khi Tag không khớp mới đọc cc.Range để tránh tạo RCW không cần thiết
                        bool isTargetTag = cc.Tag != null && cc.Tag.StartsWith("ID:C");                        
                        if (isTargetTag)            // Tiến hành xóa nếu thỏa điều kiện
                        {
                            cc.LockContentControl = false;
                            cc.LockContents = false;
                            cc.Delete(false);       // Xóa khung, giữ lại text
                        }
                    }
                    catch
                    {                       
                        // Nếu 1 ContentControl bị lỗi, bỏ qua nó và tiếp tục xóa các ContentControl khác!
                    }
                    finally
                    {
                        if (cc != null)
                        {
                            Marshal.ReleaseComObject(cc);
                        }
                    }
                }

                Marshal.ReleaseComObject(ccs);
            }
            catch
            {
                // Nuốt lỗi COM tổng nếu Word đóng dở dang
            }
            finally
            {
                ResumeLayout(true);                                             // Khôi phục lại Layout cho WinForms                
                if (Doc != null) Doc.Saved = saveState;      // Khôi phục trạng thái Saved của file                
            }
        }

        // CleanUp để dọn dẹp bộ nhớ. KHÔNG CẦN thêm IDisposable vào FormMain, vì bản thân UserControl (lớp cha) đã kế thừa IDisposable rồi!
        protected override void OnHandleDestroyed(EventArgs e)  //Chạy khi Cửa sổ Word bị đóng (HWND bị tiêu hủy)
        {
            
            base.OnHandleDestroyed(e);  // Kích hoạt Dispose() để dọn RAM mà không cần đợi Ribbon->CleanupHostTaskPane. Việc này dự phòng trường hợp CleanupHostTaskPane không chạy
            if (!_isDisposed)
            {
                this.Dispose();
            }
        }
        protected override void Dispose(bool disposing)
        {
            if (_isDisposed) return; // Nếu đã Dispose rồi thì thoát ngay
            // WinForms đã tự quản lý việc ngắt gọi nhiều lần qua parameter 'disposing' và thuộc tính 'this.IsDisposed'
            if (disposing)
            {
                if (Globals.Ribbons.Ribbon1.drD_Select.SelectedItemIndex == 1) ClearTempContentControls();  //Xóa CC tạm
                
                // Phải ngắt Event Handlers trước khi xóa Data để tránh DataGridView bắn sự kiện SelectionChanged vào code handler trong lúc Data đang bị xóa.                
                _fwInitDataEvents?.Dispose(); _fwInitDataEvents = null;
                _fwInitControls?.Dispose(); _fwInitControls = null;
                _fwOnForm?.Dispose(); _fwOnForm = null;

                if (GridBinding != null)            // Ngắt Binding Grid
                {
                    dtvProblem.DataSource = null;
                    GridBinding = null;             // Thêm dòng này cho chắc
                }
                
                if (LstProblem != null)             // Dispose từng phần tử trong List Problems (Rất quan trọng)
                {
                    foreach (Problem p in LstProblem) p?.Dispose(); // Kiểm tra null trước khi gọi Dispose để an toàn tuyệt đối                       
                    LstProblem.Clear();             // Xóa sạch list
                    LstProblem = null;
                }
                
                // LƯU Ý: Không Dispose HostTaskPane! Vì TaskPane chứa Control này, Control lại đi giết "cha" mình (TaskPane) 
                // trong khi "ông nội" (ThisAddIn) đang định xóa TaskPane -> Dễ gây lỗi Access Violation. Hãy để ThisAddIn tự Remove TaskPane.
                HostTaskPane = null;                
                if (components != null)             // Dispose các components của Designer (nếu có)
                {
                    components.Dispose();
                }
                // -----------------------------------------------------------
            }
            _isDisposed = true;
            base.Dispose(disposing);                // Gọi về lớp cha để nó dọn dẹp các Button, Label, Panel...
        }                     
    }
}
