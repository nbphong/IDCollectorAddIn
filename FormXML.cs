using IDCollectorAddIn.SubForms;
using IDCollectorAddIn.SubFrameworks;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using Word = Microsoft.Office.Interop.Word;

namespace IDCollectorAddIn
{
    public partial class FormXML : UserControl, IFormXML
    {
        private InitControls _fwInitControls;
        private FrameworksFormXML _fwOnFormXML;
        private XmlDataEvents _fwXmlDataEvents;
        private XmlHelper _xmlHelper = new XmlHelper();
        public Microsoft.Office.Tools.CustomTaskPane HostTaskPane { get; set; }   //Biến ghi nhận taskPane chứa form
        private Word.Document _doc;
        private string _filterString;

        private readonly List<ComboBox> _cboCBD;
        
        private OpenedDocManager _openedDoc = new OpenedDocManager();

        private List<XmlProblem> _lstProblem = new List<XmlProblem>();

        // ÁNH XẠ CÁC CONTROL TRÊN FORM THEO MẪU CỦA INTERFACE         
        public DataGridView DtvProblem => dtvProblem;
        public Word.Document Doc
        {
            get
            {
                try
                {
                    return (HostTaskPane?.Window as Word.Window)?.Document;
                }
                catch
                {
                    return null; // Trả về null an toàn nếu cửa sổ Word đã bị đóng
                }
            }
        }
        public bool IsDocx => CommonHelper.IsDocx(Doc);
        public List<ComboBox> CboCBD => _cboCBD;
        public string FilterString
        {
            get => _filterString;
            set
            {
                _filterString = value;  //Computed Property: Khi _filterFromRibbon nhận giá trị, sẽ thực hiện lọc ngay                
                ApplyFilter();          //Kiến thức về Computed Property và Stored Property được để trong file Hướng dẫn
            }
        }

        //-CÁC CONTROL RIÊNG CỦA CLASS FORMXML        
        public OpenedDocManager OpenedDoc
        {
            get => _openedDoc;
            set
            {
                //if (_openedDoc == value) return; Không cần so sánh _openedDoc cũ với value. Người dùng có thể mở file đang nằm trong _openedDoc, sửa đổi 
                if (_openedDoc != null) _openedDoc.PathsChanged -= OpenedDoc_PathsChanged; // Gỡ sự kiện cũ                  
                _openedDoc = value; // Cập nhật đối tượng mới. Giá trị value này CÓ THỂ bị null từ bên ngoài truyền vào!
                if (_openedDoc != null)
                {
                    _openedDoc.PathsChanged += OpenedDoc_PathsChanged; // Đăng ký sự kiện mới
                    if (_openedDoc.FilePaths.Count > 0)     // Chỉ gọi quét dữ liệu nếu đối tượng OpenedDoc mới này ĐÃ CÓ sẵn file từ trước
                    {
                        OpenedDoc_PathsChanged(this, EventArgs.Empty);
                    }
                }
            }
        }
        public List<XmlProblem> LstProblem      //Khác với formVSTO vì ở đây ta gán 1 lần cả 1 list vào LstProblem (bên VSTOform là tạo sẵn rồi add thêm vào)
        {
            get => _lstProblem;
            set
            {
                _lstProblem = value ?? new List<XmlProblem>();                
                GridBinding = new BindingList<XmlProblem>(_lstProblem); // Đồng bộ danh sách giữa BindingList và DataGridView
                if (dtvProblem != null)
                {
                    dtvProblem.DataSource = GridBinding;
                }
            }
        }
        public BindingList<XmlProblem> GridBinding { get; set; } = new BindingList<XmlProblem>();

        public FormXML()
        {
            InitializeComponent();
            DtvProblem.AutoGenerateColumns = false;            
            _cboCBD = new List<ComboBox>
            {
                cboLop, cboChuong, cboBai, cboDang, cboMucdo, cboHinhthuc
            };            
            _openedDoc.PathsChanged += OpenedDoc_PathsChanged;  // Đăng kí sự kiện cập nhật lại LstProblem ngay khi có thay đổi trên OpenedDoc
            this.Disposed += MyTaskPaneUserControl_Disposed;    // Đăng ký giải phóng file khi UserControl bị hủy
        }
        
        public void InitHelper()
        {
            if (!IsDocx) return;
            _fwInitControls = new SubFrameworks.InitControls(this);
            _fwOnFormXML = new FrameworksFormXML(this,_xmlHelper);  //_xmlHelper đã có ngay khi form khởi tạo. Chỉ cần có dữ liệu từ OpenedDoc là nó chạy được
            _fwXmlDataEvents = new XmlDataEvents(this, _fwOnFormXML);
            _fwXmlDataEvents.EnableEvents();
        }
        
        private async void OpenedDoc_PathsChanged(object sender, EventArgs e)
        {
            if (_openedDoc == null || _openedDoc.FilePaths.Count == 0) return;
            // _openedDoc có thể bị gán null từ bên ngoài.Nhưng _xmlHelper chắc chắn khác null
            // 1. Mở ProgressForm trên UI Thread
            using (var progressForm = new ProgressForm())
            {
                progressForm.Show();

                try
                {
                    // 2. Đẩy công việc xử lý nặng sang Background Thread bằng Task.Run
                    // UI Thread của Word vẫn tự do vẽ giao diện và phản hồi người dùng
                    LstProblem = await Task.Run(() =>
                        _xmlHelper.ExtractProblemsFromFiles(_openedDoc, progressForm)
                    );
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine($"Lỗi ExtractProblemsFromFiles: {ex.Message}");
                }
                finally
                {
                    // 3. Đóng ProgressForm khi hoàn tất
                    progressForm.Close();
                }
            }

            // Cập nhật lại UI chính (Ví dụ: Refresh DataGridView/ListView) nếu cần
            // UpdateUI();
        }
        public void RefreshData()
        {

        }
        private void ApplyFilter()
        {
        }
        // GIẢI PHÓNG TOÀN BỘ FILE HANDLE KHI ĐÓNG TASKPANE
        private void MyTaskPaneUserControl_Disposed(object sender, EventArgs e)
        {
            if (_openedDoc != null)
            {
                _openedDoc.PathsChanged -= OpenedDoc_PathsChanged; // Gỡ Handler
                _openedDoc.Dispose(); // Đóng tất cả Stream
            }
        }        
        
        private void butt_GanID_Click(object sender, EventArgs e)
        {
            _fwOnFormXML.butt_GanID_Click(sender, e);
        }

        
        private void buttSave_Click(object sender, EventArgs e)
        {
            _fwOnFormXML.SaveCurrentEditedProblem();
        }
    }
}
