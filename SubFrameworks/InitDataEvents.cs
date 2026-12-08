using IDCollectorAddIn.Properties;
using Microsoft.Office.Interop.Word;
using Microsoft.Office.Tools.Word;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Xml.Serialization;
using static System.Net.Mime.MediaTypeNames;
using static System.Windows.Forms.VisualStyles.VisualStyleElement;
using Word = Microsoft.Office.Interop.Word;
namespace IDCollectorAddIn.SubFrameworks
{
    internal class InitDataEvents: IDisposable
    {
        private FormVSTO _formVsto;        
        private FrameworksCommon _fwComm = new FrameworksCommon();
        private Word.Document _doc;         // tham chiếu lưu lại formVsto.Doc để gỡ các sự kiện sau khi formVsto.Doc bị đóng (==null)
        private bool _isDisposed = false;   // Cờ chống chạy dọn dẹp lặp lại                     
        public InitDataEvents(FormVSTO formVsto)
        {
            this._formVsto = formVsto ?? throw new ArgumentNullException(nameof(formVsto));
            // Lưu tạm _doc, nếu lúc này formVsto.Doc chưa sẵn sàng thì EnableEvents sẽ lấy lại
            this._doc = formVsto.Doc;
        }
        public void EnableEvents()
        {
            if (_formVsto == null || _formVsto.IsDisposed) return;
            //Đảm bảo _doc luôn cập nhật đúng con trỏ Word Document
            if (this._doc == null)
            {
                this._doc = _formVsto.Doc;
            }

            // Đăng ký UI Event an toàn (Hủy trước - Đăng ký sau)
            _formVsto.TabControl.SelectedIndexChanged -= TabControl_SelectedIndexChanged;
            _formVsto.TabControl.SelectedIndexChanged += TabControl_SelectedIndexChanged;
            _formVsto.DtvProblem.CurrentCellDirtyStateChanged -= DataGridView_CurrentCellDirtyStateChanged;
            _formVsto.DtvProblem.CurrentCellDirtyStateChanged += DataGridView_CurrentCellDirtyStateChanged;

            /*Kích hoạt 4 sự kiện trên ID: Vì việc này thực hiện khi có Form, do đó luôn đảm bảo problem khác rỗng*/
            _doc.ContentControlOnEnter += ContentControlOnEnter;
            _doc.ContentControlOnExit += ContentControlOnExit;
            _doc.ContentControlBeforeDelete += Doc_ContentControlBeforeDelete; ;
            _doc.ContentControlAfterAdd += Doc_ContentControlAfterAdd;
        }
        private void DataGridView_CurrentCellDirtyStateChanged(object sender, EventArgs e)
        {
            if (_formVsto.DtvProblem.IsCurrentCellDirty)
            {                
                _formVsto.DtvProblem.CommitEdit(DataGridViewDataErrorContexts.Commit);    // Lệnh này ép DataGridView "Lưu ngay lập tức" thay vì đợi mất focus
            }
        }

        private void TabControl_SelectedIndexChanged(object sender, EventArgs e)
        {            
            if (_formVsto.DtvProblem.RowCount == 0) return;
            int index = _formVsto.DtvProblem.CurrentCell.RowIndex;
            if (index < 0 || index > _formVsto.DtvProblem.RowCount) return;
            Problem p = _formVsto.DtvProblem.Rows[index].DataBoundItem as Problem;
            switch (_formVsto.TabControl.SelectedIndex)
            {
                case 0:
                    _fwComm.pushComboBoxs1(p.IDText, p.type, _formVsto.CboCBD);
                    break;
                case 1:        //Khi chuyển qua tabpage2 (chứa Rating,nguồn) thì lấy dữ liệu của dòng hiện tại rồi push lên các comboBox            
                    _fwComm.pushComboBox2(p, _formVsto.ComboBoxes2);                    
                    break;
                case 2:         //Khi chuyển qua tabpage3 (chứa RichtextBox) thì lấy dữ liệu của dòng hiện tại rồi push rtBox                                       
                    Range rgn = _fwComm.rgnOfproblem(p, -1, _formVsto.LstProblem);
                    _fwComm.setData_RichtextBox(p,_fwComm.IndexOf(p,_formVsto.LstProblem), _formVsto.rtbProblem, _formVsto.LstProblem);                    
                    break;
            }            
        }
        
        /* Kết quả currentSelection (type,index,gridIndex,rgn)
        TH0: Click 1 row trên datagridview ->index = index câu tương ứng trong binding, gridIndex: row hiện tại, rgn: Range của ID bên file Word
        TH1: Click vào 1 ID trên file Word ->index = index câu tương ứng trong binding, gridIndex: row hiện tại, rgn: Range của ID bên file Word
        TH2: Click 1 phương án của câu Đ-S ->index = index câu Đ-S, gridIndex: row tương ứng, rgn: Chứa a),b),c) hoặc d)
        TH3: Chọn 1 vùng tự do Chứa a),b),c) hoặc d). Ta không tìm vị trí của vùng này để tối ưu tốc độ, rgn: Chứa a),b),c) hoặc d)
        TH4: Chọn 1 vùng tự do Không chứa a),b),c),d). Ta không tìm vị trí của vùng này để tối ưu tốc độ
        TH5: Click vào 1 subID ->index = index câu Đ-S, gridIndex:-1, rgn: Chứa a),b),c) hoặc d)
        */

        /*bool canExit(Microsoft.Office.Tools.Word.SelectionEventArgs e)
        {
            *//*Nếu click vào biên trái của 1 ID thì đặt flagExitCC thành true ->Dùng để xử lý trong trường hợp chọn 1 vùng bắt đầu bởi 1 ID*//*
            Word.ContentControl par = Globals.ThisAddIn.Application.Selection.Range.ParentContentControl;
            notProcessCC = (par != null && e.Selection.Range.Start == par.Range.Start);

            *//*Khi click 1 điểm hoặc chọn 1 vùng thì không xử lý trong các trường hợp sau:
             + Click hoặc chọn 1 vùng là ID hoặc SubID
             + Click vào vùng đã chọn trước đó
             * Mở lại comboBox5 (Khi click vào a),b),c),d) thì comboBox5 bị khoá). *//*
            _formVsto.cboCBD[5].Enabled = true; _formVsto.cboCBD[5].SelectedIndex = 0;
            Range ergn = e.Selection.Range; int i = e.Selection.Range.Start, j = e.Selection.Range.End;
            if (ergn.ParentContentControl != null) return true;
            if (_formVsto.currentSelection.rgn != null && _formVsto.currentSelection.type == 2 && i == j && ergn.InRange(_formVsto.currentSelection.rgn)) return true;            
            return false;
        }*/
        /*public void Set_currentSelection(Selection currSelect)
        {
            *//*if (e.Range.ParentContentControl !=null) return;
            if (e.Range.Start == e.Range.End)
            {
                //Nếu click vào 1 điểm thì phải có a),b),c),d) thì ghi nhận vào currentSelection.
                int luuSt = e.Range.Start, luuEn = e.Range.End;
                Range rgn = e.Range.Duplicate;
                if (Globals.Ribbons.Ribbon1.ckBox_giamsat.Checked == false) return; //Nếu người dùng tắt chức năng giám sát thì kết quả là trường hợp 3 ở dưới
                int maxCount = 3;
                if (rgn.ParentContentControl != null) return;
                int L = Math.Abs(rgn.MoveStartUntil("abcd", -maxCount));
                int R = Math.Abs(rgn.MoveEndUntil(").>", maxCount));
                rgn.Start = (L > 0 && L < maxCount) ? rgn.Start - 1 : luuSt;
                rgn.End = (R > 0 && R < maxCount) ? rgn.End + 1 : luuEn;
                if (rgn.Text == null) return;
                //Cố gắng di chuyển ra hai bên để tìm các a),b),c),d). Nếu có thì ghi nhận Item1 = vị trí câu ĐS, Item2 = range chứa a), b), c), d)
                string text = Regex.Replace(rgn.Text, @"[^abcd).>]", "");
                if (Regex.Match(text, @"^[abcd][\)\.\>]").Success)
                {
                    int i = _fwComm.IndexOf(e.Range, _formVsto.LstProblem) - 1;
                    if (_formVsto.LstProblem[i].type == 1)
                    {
                        _formVsto.currentSelection.SetValue(2, i, rgn);
                        rgn.Select();
                        _formVsto.cboCBD[5].SelectedIndex = 0; _formVsto.cboCBD[5].Enabled = false;
                    }
                }
            }
            //Nếu là chọn 1 vùng thì kiểm tra Vùng chọn chứa a),b),c),d) ->TH3
            else*//*

            if (currSelect.Range.ParentContentControl != null) return;
            if (currSelect.Type == Word.WdSelectionType.wdSelectionNormal && currSelect.Range.Text!=null && Regex.Match(currSelect.Range.Text.Trim(), @"^[abcd][\)\.\>]").Success)
            {                
                return;
            }
            // ->TH4: Vùng chọn là 1 vùng tự do
            
        }        */
        /*private void VstoDoc_SelectionChange(object sender, Microsoft.Office.Tools.Word.SelectionEventArgs e)
        {
			*//*Nếu click hoặc chọn 1 vùng trên file Word thì đánh giá để đưa về TH2,TH3 hay TH4*//*
			//if (canExit(e)) return;                                    
            try
            {
                var currSelect = Globals.ThisAddIn.Application.Selection;
                if (currSelect != null && currSelect.Type == Word.WdSelectionType.wdSelectionNormal || currSelect.Type == Word.WdSelectionType.wdSelectionIP) 
                    Set_currentSelection(currSelect);                
            }
            // Khi lỗi COM xảy ra, tái tạo lại dữ liệu trên form để tránh gây lỗi. 
            catch (System.Runtime.InteropServices.COMException) 
            {
                _fwComm.UpdateView(_formVsto.LstProblem, _formVsto.GridBinding);                
            }            
        }*/
        private bool ValidID(string ID)
        {
            return Regex.IsMatch(ID, Resources.ID_pattern, RegexOptions.IgnoreCase);            
        }
        private void ContentControlOnEnter(Microsoft.Office.Interop.Word.ContentControl ContentControl)
        {            
            Range rgn = null;
            try
            {                
                rgn = ContentControl.Range;     // 1. Lấy Range RA MỘT LẦN DUY NHẤT để tái sử dụng
                string text = rgn.Text;         // Lấy text ra biến string C# cho nhẹ
                string title = ContentControl.Title;               
                if (title == null || string.IsNullOrEmpty(text)) return;    // Kiểm tra nhanh điều kiện null/empty
                
                text = text.Trim(); // Xử lý chuỗi
                // --- TRƯỜNG HỢP 1: Title là ID ---
                if (title == "ID" && ValidID(text))
                {
                    int index = _fwComm.IndexOf(ContentControl, _formVsto.LstProblem);
                    if (index == -1) return;
                    Problem p = _formVsto.LstProblem[index];
                    int gridIndex = _fwComm.IndexOf(p, _formVsto.GridBinding);
                    if (gridIndex != -1)
                    {                        
                        _formVsto.DtvProblem.CurrentCell = _formVsto.DtvProblem[1, gridIndex];      // Cập nhật Grid                        
                        switch (_formVsto.TabControl.SelectedIndex)         // Cập nhật UI theo Tab
                        {
                            case 0:                                
                                _fwComm.pushComboBoxs1(p.valueOf("ID"), p.type, _formVsto.CboCBD);  // Dùng biến p.valueOf("ID") thay vì gọi lại COM
                                break;
                            case 1:
                                _fwComm.pushComboBox2(p, _formVsto.ComboBoxes2);
                                break;
                            case 2:                                
                                Range rgnTemp = null;                       // Chỗ này bạn đã làm Tốt (có Release rgn nội bộ), giữ nguyên logic
                                try
                                {
                                    rgnTemp = _fwComm.rgnOfproblem(p, index, _formVsto.LstProblem);
                                    if (rgnTemp != null) _fwComm.setData_RichtextBox(p, index, _formVsto.rtbProblem, _formVsto.LstProblem);
                                }
                                finally
                                {                                    
                                    if (rgnTemp != null) Marshal.ReleaseComObject(rgnTemp); // Release ngay tại chỗ vì biến này cục bộ
                                }
                                break;
                        }
                    }
                    return;
                }

                // --- TRƯỜNG HỢP 2: Title là SubID --- Nếu click vào SubID 
                if (title.StartsWith("SubID"))
                {
                    string idStr = title.Split(':')[1];                    
                    _fwComm.pushComboBoxs1(idStr, 0, _formVsto.CboCBD);
                    // Ở đây dùng lại biến 'rng' đã khai báo ở đầu. Thay vì viết: _fwComm.IndexOf(ContentControl.Range...) -> Tạo leak// Ta viết: _fwComm.IndexOf(rng...) -> An toàn
                    int index = _fwComm.IndexOf(rgn, _formVsto.LstProblem) - 1;
                    if (index == -1) return;
                    int gridIndex = _fwComm.IndexOf(_formVsto.LstProblem[index], _formVsto.GridBinding);
                    if (gridIndex == -1) return;

                    _formVsto.DtvProblem.CurrentCell = _formVsto.DtvProblem[1, gridIndex];
                    return;
                }
            }
            catch { }                            
            finally
            {                
                if (rgn != null) Marshal.ReleaseComObject(rgn);                         // 1. Giải phóng Range mà ta đã cache ở đầu hàm
                if (ContentControl != null) Marshal.ReleaseComObject(ContentControl);   
                // 2. Giải phóng tham số đầu vào (ContentControl). Vì nó đã xong nhiệm vụ, không lưu vào đâu cả. Nếu không giải phóng thì GC cũng sẽ dọn nhưng nếu lặp lại thao
                //tác này nhiều lần -> rác RCW sinh ra sẽ nhiều sau mỗi lần click vào 1 ID
            }
        }
        /*private void GridBinding_ListChanged(object sender, ListChangedEventArgs e)
        {
            if (e.ListChangedType == ListChangedType.ItemChanged)
            {
                BindingList<Problems> peopleList = _formVsto.GridBinding;
                // 1. Biết vị trí item bị thay đổi
                int changedIndex = e.NewIndex;
                MessageBox.Show($"Nội dung item tại vị trí: {changedIndex} đã thay đổi.");

                // 2. Lấy item bị thay đổi
                var changedItem = peopleList[changedIndex];
                MessageBox.Show($"Item bị thay đổi: {changedItem.ToString()}");

                // 3. Biết thuộc tính nào của item bị thay đổi
                if (e.PropertyDescriptor != null)
                {
                    string propertyName = e.PropertyDescriptor.Name;
                    MessageBox.Show($"Thuộc tính bị thay đổi là: {propertyName}");

                    // Lấy giá trị mới (từ item đã được cập nhật)
                    object newValue = e.PropertyDescriptor.GetValue(changedItem);
                    MessageBox.Show($"Giá trị mới của thuộc tính {propertyName}: {newValue}");
                }
            }
        }*/


        /*Việc thêm 1 mới 1 problem phụ thuộc event Doc_ContentControlAfterAdd. Có 3 kiểu add problem:
         Kiểu 1: Thêm mới 1 ID tại vị trí index -> Phải dùng tìm kiếm nhị phân để xác định index. Kiểu này dùng trong TH click 1 vị trí rồi thêm ID
         Kiểu 2: Thêm mới 1 ID vào cuối Binding -> Dùng phương thức Add. Kiểu này dùng trong TH tạo các ID bắt đầu bằng "Câu..."
         Kiểu 3: Thêm mới 1 ID bằng cách Paste. Kiểu thêm này liên quan đến thao tác xóa 1 contentControl. Do đó ta xử lý TH này trong phần InitForm*/
        private void Doc_ContentControlAfterAdd(Word.ContentControl cc, bool InUndoRedo)
        {
            // Khai báo biến COM cần quản lý
            Range ccRange = null; Word.Font ccFont = null;
            try
            {                
                string tagFromButton = string.Empty;    // 1. Lấy dữ liệu từ nút bấm (nếu có). Lưu ý: Lấy xong xóa ngay để tránh dùng nhầm cho lần sau
                if (_formVsto.butt_GanID.Tag != null)
                {
                    tagFromButton = _formVsto.butt_GanID.Tag.ToString();
                    _formVsto.butt_GanID.Tag = null;     // Reset ngay sau khi lấy
                }

                ccRange = cc.Range;
                string ccText = ccRange.Text ?? string.Empty; // Check null an toàn

                // -----------------------------------------------------------
                // CASE 1: Nếu là Undo/Redo -> Thêm lại vào List để quản lý (nếu hợp lệ)
                // -----------------------------------------------------------
                if (InUndoRedo)
                {
                    if (cc.Title == "ID" && ValidID(ccText.Trim()))                                            
                        _fwComm.add(cc, cc.Tag, _formVsto.LstProblem, _formVsto.GridBinding); // Thêm cc vào List -> cc sẽ sống cùng List                    
                    return; // Thoát luôn
                }

                // -----------------------------------------------------------
                // CASE 2: TẠO MỚI ID (Từ nút Gán ID). Tag có dạng: "ID:[...]"
                // -----------------------------------------------------------
                if (!string.IsNullOrEmpty(tagFromButton) && tagFromButton.StartsWith("ID"))
                {                    
                    ccFont = ccRange.Font;                      // Chỉ khởi tạo Font khi thực sự cần dùng (Tiết kiệm bộ nhớ)                    
                    ccRange.Text = tagFromButton.Substring(3);  // Cắt bỏ chữ "ID. Cập nhật ID lên Word
                    cc.Title = "ID"; ccFont.Color = WdColor.wdColorBlue; ccFont.Bold = 1;
                    // Tạo Tag đầy đủ và thêm vào List
                    string fullTag = tagFromButton + ";SubID:;dayused:;rating:;nangluc:;nguon:;tiledung:;";
                    _fwComm.add(cc, fullTag, _formVsto.LstProblem, _formVsto.GridBinding);
                    return;
                }

                // -----------------------------------------------------------
                // CASE 3: TẠO SUB-ID (Từ nút Gán ID). Tag có dạng: "SubID:[...]" -> Trường hợp này không thêm ContentControl mới vào List, chỉ update data
                // -----------------------------------------------------------
                if (!string.IsNullOrEmpty(tagFromButton) && tagFromButton.StartsWith("SubID"))
                {
                    int parentIndex = _fwComm.IndexOf(ccRange, _formVsto.LstProblem) - 1;  // Tìm vị trí của câu hỏi cha (ID) ngay trước SubID này                    
                    if (parentIndex >= 0 && parentIndex < _formVsto.LstProblem.Count)      // KIỂM TRA AN TOÀN TRƯỚC KHI DÙNG (Fix lỗi Crash)
                    {
                        cc.Tag = parentIndex.ToString();                                // Lưu tạm index cha vào tag sub (tùy logic của bạn) -> Hình như không cần lưu nó nữa (Xem lại)
                        cc.Title = tagFromButton;
                        Problem p = _formVsto.LstProblem[parentIndex];
                        string[] parts = tagFromButton.Split(':');                      // Lấy phần trong ngoặc [x.x.x]. Dùng Split an toàn hơn thì nên tạo mảng parts tạm
                        if (parts.Length > 1)                        
                            p.modifySubID(parts[1], add: true, del: false);                        
                    }
                    //Không Release(cc) ở đây vì nó là tham số Event. Khi không Add vào List, nó sẽ tự được GC dọn dẹp wrapper khi hết hàm.
                    return;
                }
                // -----------------------------------------------------------
                // CASE 4: PASTE (Copy paste từ chỗ khác sang). Lúc này tagFromButton == null, Tag của nó đã có, ta chỉ cần thêm vào Binding. Chú ý chỉ thêm các ID thực sự, không thêm SubID
                // -----------------------------------------------------------
                if (string.IsNullOrEmpty(tagFromButton) && cc.Title == "ID" && ValidID(ccText.Trim()))                                    
                    _fwComm.add(cc, string.Empty, _formVsto.LstProblem, _formVsto.GridBinding);                
            }
            catch (Exception ex)
            {                
                System.Windows.Forms.MessageBox.Show("Lỗi thêm ID: " + ex.Message);     // MessageBox để biết nếu Logic bị sai
            }
            finally
            {                
                if (ccFont != null) Marshal.ReleaseComObject(ccFont);
                if (ccRange != null) Marshal.ReleaseComObject(ccRange);
                // KHÔNG Release(cc) ở đây vì:
                // Trường hợp 1. Nếu đã Add vào List -> Nó cần sống.
                // Trường hợp 2. Nếu không Add (SubID) -> Nó là tham số input, để tự hủy an toàn hơn.
            }
        }
        private void Doc_ContentControlBeforeDelete(Word.ContentControl OldContentControl, bool InUndoRedo)
        {            
            if (OldContentControl.Title == "ID")
                _fwComm.remove(OldContentControl, _formVsto.LstProblem, _formVsto.GridBinding);            
        }        
        private void ContentControlOnExit(Microsoft.Office.Interop.Word.ContentControl ContentControl, ref bool Cancel)
        {
            //Chỉ cập nhật thay đổi trên Word với ID. SubID phải được cập nhật qua nút gán ID
            //Nếu người dùng đổi ID.Text trên Word thì Tag vẫn lưu ID cũ. Nếu ID mới thỏa điều kiện thì update vào Tag, lúc này câu hỏi mới thực sự thay đổi
            Word.ContentControl cc = ContentControl;
            Problem tmp = new Problem(cc);    //Để lấy ID cũ
            string oldID = tmp.valueOf("ID"); string newID = "";
            Word.Range rgn = null; 
            try
            {
                rgn = cc.Range; newID = rgn.Text.Trim();                               
                if (cc.Title == "ID" && !ValidID(newID))
                {                    
                    rgn.Text = oldID;
                    return;
                }
                if (cc.Title == "ID" && ValidID(newID) && newID != oldID)
                {
                    int index = _fwComm.IndexOf(tmp, _formVsto.LstProblem);    //Lấy chỉ số của ID vừa rời đi (chứa ID cũ)                                              
                    if (index == -1) return;
                    _fwComm.update(index, _formVsto.LstProblem, newID);
                    _fwComm.pushComboBoxs1(newID, tmp.type, _formVsto.CboCBD);
                }
            }
            finally     //Lưới an toàn cuối cùng
            {
                if (rgn != null) Marshal.ReleaseComObject(rgn);
                if (tmp != null) { tmp.Dispose(); tmp = null; }
            }
  
        }        
        /*public void createList(int index, Word.Document Doc, List<Problem> LstProblem)
        {
            LstProblem.Clear();
            foreach (Word.ContentControl item in Doc.ContentControls)
                if (item.Type == Word.WdContentControlType.wdContentControlText && item.Title == "ID")
                {                                        
                    LstProblem.Add(new Problem(item));
                }           

        }*/
        public void DisableEvents()
        {
            if (_formVsto != null && !_formVsto.IsDisposed)
            {
                _formVsto.TabControl.SelectedIndexChanged -= TabControl_SelectedIndexChanged;
                _formVsto.DtvProblem.CurrentCellDirtyStateChanged -= DataGridView_CurrentCellDirtyStateChanged;
                try
                {                    
                    if (_doc != null)
                    {
                        _doc.ContentControlOnEnter -= ContentControlOnEnter;
                        _doc.ContentControlOnExit -= ContentControlOnExit;
                        _doc.ContentControlBeforeDelete -= Doc_ContentControlBeforeDelete; ;
                        _doc.ContentControlAfterAdd -= Doc_ContentControlAfterAdd;                        
                    }
                }
                catch
                {
                    // Bỏ qua lỗi nếu Document đã bị hủy/đóng trước đó
                }
            }                
        }
        public void Dispose()
        {
            if (_isDisposed) return;    // Nếu đã Dispose rồi thì bỏ qua ngay lập tức
            DisableEvents();            // 1. Ngắt toàn bộ sự kiện đã đăng ký
            _doc = null;
            _formVsto = null;           // 2. Tự cắt đứt tham chiếu ngược về Form
            _isDisposed = true;
            GC.SuppressFinalize(this);
        }
    }
}
