using DocumentFormat.OpenXml.Spreadsheet;
using IDCollectorAddIn.SubForms;
using IDCollectorAddIn.SubFrameworks;
using Microsoft.Office.Core;
using Microsoft.Office.Interop.Word;
using Microsoft.Office.Tools;
using Microsoft.Office.Tools.Ribbon;
using System;
using System.Collections;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using Word = Microsoft.Office.Interop.Word;
namespace IDCollectorAddIn
{
    public partial class Ribbon1
    {
        private FrameworksOnRibb _fwOnRibb = new FrameworksOnRibb();
        private FrameworksCommon _fwCommon = new FrameworksCommon();
       // private Microsoft.Office.Tools.CustomTaskPane currentTaskPane { get; set; }               
        
        private void button1_Click(object sender, RibbonControlEventArgs e)
        {
            _fwOnRibb.CreateID();
        }        
        /*TẠO TaskPane + FormMain ---------------------------------------------------------------*/        
        public void ShowTaskPane<T>(string title = "ID Collector") where T : UserControl, IFormCommon, new()
        {
            var app = Globals.ThisAddIn.Application;
            bool isOpeningVSTO = typeof(IFormVSTO).IsAssignableFrom(typeof(T));
            bool isOpeningXML = typeof(IFormXML).IsAssignableFrom(typeof(T));
            if (app.Documents.Count == 0) return;

            // XỬ LÝ ĐIỀU KIỆN MỞ DOCUMENT THEO LOẠI FORM            
            if (isOpeningVSTO && app.Documents.Count == 0) return;   // Nếu là FormVSTO và không có document nào -> Thoát
            if (isOpeningXML)
            {
                Word.Document showDoc = app.Documents.Add();
                if (showDoc.ActiveWindow != null) showDoc.ActiveWindow.Caption = "IDCollector-ShowQuestion";
            }

            var activeWindow = app.ActiveWindow;
            if (activeWindow == null || !CommonHelper.IsDocx(activeWindow.Document)) return;                                                             
            Microsoft.Office.Tools.CustomTaskPane targetPane = null;
            var customPanes = Globals.ThisAddIn.CustomTaskPanes;

            // Loại bỏ các Pane đã đóng. DUYỆT PANE TRÊN ACTIVE WINDOW để tìm Pane cùng loại & Xóa Pane đối nghịch
            for (int i = customPanes.Count - 1; i >= 0; i--)
            {
                var pane = customPanes[i];
                try
                {
                    var paneWin = pane.Window;  // Cache lại reference COM Window                    
                    if (paneWin == null)        // Dọn rác Dead Pane (Purge inline)
                    {
                        customPanes.Remove(pane);
                        continue;
                    }
                    if (paneWin == activeWindow)
                    {
                        if (pane.Control is T)  // 2.1 Nếu đúng kiểu <T> cần mở -> Lưu lại tham chiếu
                        {
                            targetPane = pane;
                        }
                        // 2.2 Nếu gặp Pane đối nghịch (ví dụ: Đang mở VSTO mà thấy XML) -> Xóa bỏ ngay
                        else if ((isOpeningVSTO && pane.Control is IFormXML) || (isOpeningXML && pane.Control is IFormVSTO))
                        {
                            customPanes.Remove(pane);
                            (pane.Control as IDisposable)?.Dispose();
                        }
                    }
                }
                catch
                {
                    customPanes.Remove(pane);
                }
            }

            // BƯỚC 3: NẾU ĐÃ TỒN TẠI PANE CÙNG KIỂU <T> TRÊN ACTIVE WINDOW
            if (targetPane != null)
            {
                if (!targetPane.Visible) // Pane đang bị ẩn -> Làm mới dữ liệu & Mở lại
                {
                    targetPane.Visible = true; // Bật giao diện tức thì. Đẩy RefreshData vào Queue xử lý sau khi UI đã vẽ xong
                    if (targetPane.Control is IFormCommon formCommon)
                    {
                        (targetPane.Control as UserControl)?.BeginInvoke(new Action(() =>
                        {
                            formCommon.RefreshData();
                        }));
                    }

                }
                return;
            }

            // BƯỚC 4: NẾU CHƯA CÓ PANE NÀO -> KHỞI TẠO MỚI 
            T newForm = new T();
            var newPane = customPanes.Add(newForm, title, activeWindow);
            newPane.DockPosition = Microsoft.Office.Core.MsoCTPDockPosition.msoCTPDockPositionLeft;
            newPane.Width = 420;
            newForm.HostTaskPane = newPane;     // Gán HostTaskPane -> Kích hoạt con trỏ COM 'Doc'                      
                                                // KIỂM TRA: Nếu là FormXML thì bơm dữ liệu OpenedDoc vào trước                           
            if (newForm is IFormXML xmlForm)
            {
                // Khi ấn nút "Tạo bảng XML" -> Có FilePaths -> Gọi xmlForm. Lúc này thuộc tính set của OpenedDoc chạy và lập được bảng luôn
                // Hàm RefreshData() không cần có chức năng lập bảng
                xmlForm.OpenedDoc = openedDocs;
            }
            newPane.Visible = true;
            newForm.InitHelper();               // MỌI THỨ HỢP LỆ -> Mới kích hoạt InitControls & Nạp dữ liệu                                                       
            newForm.BeginInvoke(new Action(() => {newForm.RefreshData();}));    // Đẩy nạp dữ liệu heavy ra sau khi khung TaskPane đã hiển thị lên màn hình
            AttachShutdownEvent(newPane);       // ĐIỂM SÁNG KIẾN TRÚC: Chuyển sang vstoDoc & Đăng ký sự kiện Shutdown
            return;
        }

        private static void AttachShutdownEvent(Microsoft.Office.Tools.CustomTaskPane pane)
        {
            if (pane == null) return;           
            var win = pane.Window as Word.Window;   // Lấy Document trực tiếp từ Window của TaskPane
            var nativeDoc = win?.Document;
            if (nativeDoc == null) return;
            
            // Chuyển sang VSTO Host Item để gắn thêm sự kiện Close file Word
            try
            {                
                Microsoft.Office.Tools.Word.Document vstoDoc = Globals.Factory.GetVstoObject(nativeDoc);
                
                if (vstoDoc != null)
                {
                    
                    EventHandler shutdownHandler = null;
                    shutdownHandler = (sender, e) =>
                    {                        
                        vstoDoc.Shutdown -= shutdownHandler;    // Gỡ handler trước để tránh rò rỉ bộ nhớ                        
                        CleanupHostTaskPane(pane);              // Tự dọn dẹp chính Pane này khi file đóng
                    };
                    vstoDoc.Shutdown += shutdownHandler;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"GetVstoObject error: {ex.Message}");
            }
        }

        private static void CleanupHostTaskPane(Microsoft.Office.Tools.CustomTaskPane pane)
        {
            if (pane == null) return;
            try
            {
                var control = pane.Control as IDisposable;          // Lưu tham chiếu Control TRƯỚC KHI gỡ Pane                
                control?.Dispose();                                 // 2. Dispose Form/UserControl gắn liền với Pane đó                
                Globals.ThisAddIn.CustomTaskPanes.Remove(pane);     // 1. Gỡ Pane khỏi VSTO CustomTaskPanes-> Kích hoạt OnHandleDestroyed -> Tự gọi control.Dispose()           
            }
            catch (ObjectDisposedException) { /* Pane hoặc Control đã bị tiêu hủy trước đó */ }
            catch (Exception ex) { System.Diagnostics.Debug.WriteLine($"Cleanup Pane error: {ex.Message}"); }
        }    

        /*private static void PurgeDeadPanes()    // Dọn dẹp ngầm các CustomTaskPane đã bị hỏng/đóng trên toàn bộ Add-in
        {
            var customPanes = Globals.ThisAddIn.CustomTaskPanes;
            for (int i = customPanes.Count - 1; i >= 0; i--)
            {
                var pane = customPanes[i];
                try
                {
                    if (pane.Window == null)
                    {
                        customPanes.Remove(pane);
                    }
                }
                catch
                {
                    customPanes.Remove(pane);
                }
            }
        }*/
        private void TaskPane_VisibleChanged(object sender, EventArgs e)
        {
            var pane = sender as Microsoft.Office.Tools.CustomTaskPane;
            if (pane == null) return;            
            if (pane.Visible) return;   // Nếu TaskPane vừa chuyển sang trạng thái HIỆN (Visible = true) -> Không làm gì cả

            // Lúc này TaskPane đang bị ẨN (Visible = false). Ta kiểm tra xem ẩn do TẮT FILE WORD hay chỉ do ẨN TASKPANE
            try
            {
                var win = pane.Window as Word.Window;                
                if (win == null || win.Document == null)    // Nếu cửa sổ hoặc Document đã bị hủy (Đóng file Word)
                {
                    CleanupTaskPane(pane);
                }
            }
            catch
            {
                // Con trỏ COM đã ngắt kết nối (RPC_E_DISCONNECTED) -> File Word chắc chắn đã đóng!
                CleanupTaskPane(pane);
            }
        }
        private void CleanupTaskPane(Microsoft.Office.Tools.CustomTaskPane pane)
        {            
            pane.VisibleChanged -= TaskPane_VisibleChanged;     // Hủy đăng ký sự kiện để giải phóng tài nguyên
            Globals.ThisAddIn.CustomTaskPanes.Remove(pane);     // Gỡ Pane khỏi danh sách CustomTaskPanes của VSTO
            if (pane.Control is IDisposable disposableControl)  // Dispose UserControl (Form) gắn với Pane
            {
                disposableControl.Dispose();
            }
        }


        private void butt_Taobang_Click(object sender, RibbonControlEventArgs e)
        {                     
            ShowTaskPane<FormVSTO>("ID Collector");
        }
        private void butt_Filter1_Click(object sender, RibbonControlEventArgs e)
        {
            FormVSTO form = _fwOnRibb.GetCurrentForm();
            if (form == null || form.HostTaskPane.Visible ==false|| drD_Select.SelectedItemIndex == 1 ) return;
            string key = "";
            for (int i = 0; i < 4; i++)
            {
                if (form.CboCBD[i].SelectedValue != null)
                    key = form.CboCBD[i].SelectedValue.ToString();
                else
                    key += (i == 0 ? @"\d" : @".\d");
            }            
            key += "." + (form.CboCBD[4].SelectedValue == null ? @"\d" : form.CboCBD[4].SelectedValue.ToString());
            key = key.Replace(@".", @"\.");     //Mặc dù trên thanh Debug hiển thị dấu \ thành \\ nhưng bản chất nó vẫn là dấu \

            form.RadioButts[4].Checked = true;
            form.FilterString = key;            // Nhìn thì giống gán biến, nhưng thực chất là đang chạy hàm 'set'

        }
        private void butt_Gentask1_Click(object sender, RibbonControlEventArgs e)
        {
            FormVSTO form = _fwOnRibb.GetCurrentForm();
            if (form == null || form.HostTaskPane.Visible == false || drD_Select.SelectedItemIndex == 1) return;
            _fwOnRibb.CreateTask();
        }

        private void butt_RemFilter_Click(object sender, RibbonControlEventArgs e)
        {
            FormVSTO form = _fwOnRibb.GetCurrentForm();
            if (form == null || form.HostTaskPane.Visible == false || drD_Select.SelectedItemIndex == 1) return;
            form.RadioButts[4].Checked = true;
            form.FilterString = null;        // Nhìn thì giống gán biến, nhưng thực chất là đang chạy hàm 'set'
        }

        private void butt_delete_Click(object sender, RibbonControlEventArgs e)
        {
            FormVSTO form = _fwOnRibb.GetCurrentForm();
            if (form == null || form.HostTaskPane.Visible == false || drD_Select.SelectedItemIndex == 1) return;            
            Problem p = form.DtvProblem.CurrentRow.DataBoundItem as Problem;
            int index = _fwCommon.IndexOf(p, form.LstProblem);
            _fwCommon.delete(p, index, form.LstProblem);
        }

        private void butt_add_Click(object sender, RibbonControlEventArgs e)
        {            
            FormVSTO form = _fwOnRibb.GetCurrentForm();
            if (form == null || form.HostTaskPane.Visible == false || form.LstProblem.Count==0) return;

            using (OpenFileDialog openFile = new OpenFileDialog())
            {
                openFile.Filter = "Document files (*.docx)|*.docx";
                openFile.Title = "Chọn file để lưu các câu đã chọn";
                if (openFile.ShowDialog() != DialogResult.OK) return;

                string selectedFilePath = openFile.FileName;

                // Khai báo tập trung để dễ dọn rác ở finally. 1) Nhóm xử lý copy-paste
                Document Doc = null; Range target = null; Range source = null; Range DocContent = null;
                // 2) Nhóm Range dùng để format dữ liệu sau khi chép lên file đích
                Styles styles = null; Style normalStyle = null; Word.Font targetFont = null; Paragraphs targetParas = null;
                bool isSuccess = false;         // Cờ theo dõi để Close an toàn
                bool hasSelected = false;       // Cờ kiểm tra xem có câu nào được chọn không            
                try
                {
                    Doc = Globals.ThisAddIn.Application.Documents.Open(selectedFilePath, Visible: false);
                    DocContent = Doc.Content;
                    int start = DocContent.End;     //Lưu lại vị trí đầu tiên của vùng được chép vào

                    for (int i = 0; i < form.LstProblem.Count; i++)
                    {
                        if (form.LstProblem[i].selected)
                        {
                            hasSelected = true;
                            source = _fwCommon.rgnOfproblem(form.LstProblem[i], i, form.LstProblem);
                            source.Copy();

                            target = Doc.Content;
                            target.Collapse(WdCollapseDirection.wdCollapseEnd);
                            target.PasteAndFormat(Word.WdRecoveryType.wdFormatOriginalFormatting);

                            if (source != null) Marshal.ReleaseComObject(source);
                            if (target != null) Marshal.ReleaseComObject(target);
                        }
                    }
                    // FORMAT SAU KHI COPY DỮ LIỆU                                        
                    if (hasSelected)
                    {
                        target = Doc.Range(start, DocContent.End);  // TẠO MỚI target từ Doc vì target cũ đã bị giết trong vòng lặp
                        styles = Doc.Styles;
                        normalStyle = styles[WdBuiltinStyle.wdStyleNormal];
                        target.set_Style(WdBuiltinStyle.wdStyleNormal);

                        targetFont = target.Font;
                        targetParas = target.Paragraphs;

                        targetFont.Size = normalStyle.Font.Size;
                        targetParas.Reset();
                    }
                    isSuccess = true; // Code chạy mượt mà đến đây là thành công
                }
                finally
                {                    
                    if (targetFont != null) Marshal.ReleaseComObject(targetFont);       // 1. DỌN SẠCH CÁC OBJECT ĐỊNH DẠNG
                    if (targetParas != null) Marshal.ReleaseComObject(targetParas);
                    if (normalStyle != null) Marshal.ReleaseComObject(normalStyle);
                    if (styles != null) Marshal.ReleaseComObject(styles);                   
                    if (target != null) Marshal.ReleaseComObject(target);               // 2. DỌN SẠCH RANGE
                    if (source != null) Marshal.ReleaseComObject(source); 
                    if (DocContent != null) Marshal.ReleaseComObject(DocContent);
                    
                    if (Doc != null)
                    {                        
                        Doc.Close(SaveChanges: isSuccess);   // Nếu thành công thì Save, nếu có lỗi (isSuccess = false) thì Close không lưu để bảo vệ file gốc
                        Marshal.ReleaseComObject(Doc);
                    }
                }
            }

            MessageBox.Show("Đã hoàn thành việc thêm dữ liệu!", "Information", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void butt_tronde_Click(object sender, RibbonControlEventArgs e)
        {
            _fwOnRibb.ShuffleOnTask();
        }

        private void butt_format_Click(object sender, RibbonControlEventArgs e)
        {
            _fwOnRibb.format_Task();
        }

        private void butt_merge_Click(object sender, RibbonControlEventArgs e)
        {
            _fwOnRibb.merge();
        }

        #region PHẦN XỬ LÝ FORM XML
        //List<string> lstFilePaths = new List<string>();
        OpenedDocManager openedDocs = new OpenedDocManager();
        private void buttFind_Click(object sender, RibbonControlEventArgs e)
        {
            using (var selectForm = new SelectFiles())
            {
                openedDocs.FilePaths = (selectForm.ShowDialog() == DialogResult.OK ? selectForm.Result : null); // Nếu người dùng bấm Xác nhận, lấy List<string> từ Form con ra                
            }
            if (openedDocs.FilePaths == null || openedDocs.FilePaths.Count == 0) return;
            ShowTaskPane<FormXML>("ID Collector");                       
        }
        #endregion
    }
}
