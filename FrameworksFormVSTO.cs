using IDCollectorAddIn.Properties;
using IDCollectorAddIn.SubForms;
using IDCollectorAddIn.SubFrameworks;
using Microsoft.Office.Interop.Word;
using Microsoft.Office.Tools.Word;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using Word = Microsoft.Office.Interop.Word;


namespace IDCollectorAddIn
{
    internal class FrameworksFormVSTO : IDisposable
    {
        private FormVSTO _formVsto;
        private FrameworksCommon _fwComm = new FrameworksCommon();
        private bool _isDisposed = false;
        public FrameworksFormVSTO(FormVSTO formVsto)
        {
            this._formVsto = formVsto;
        }
        
        public void dtv_CellClick(DataGridViewCellEventArgs e)
        {
            var doc = _formVsto.Doc;
            if (doc == null) return;

            using (ComTracker com =  new ComTracker()) 
            {
                if (e.RowIndex < 0 || e.ColumnIndex != 1) return;
                Problem p = _formVsto.DtvProblem.Rows[e.RowIndex].DataBoundItem as Problem;                
                int index = _fwComm.IndexOf(p, _formVsto.LstProblem);          //index: index tương ứng với ID hiện tại bên file Word            
                if (index != -1)
                {                    
                    var rgn = com.Track(_fwComm.rgnOfproblem(p, index, _formVsto.LstProblem));
                    if (rgn != null)
                    {
                        rgn.Select(); doc.ActiveWindow.ScrollIntoView(rgn, true);
                        // Ép cửa sổ cuộn để đưa Range này lên trên cùng. Tham số 'true' nghĩa là: Căn mép trên của Range vào mép trên cửa sổ
                        if (_formVsto.TabControl.SelectedIndex ==  2)
                            _fwComm.setData_RichtextBox(p, index, _formVsto.rtbProblem, _formVsto.LstProblem);
                        if (_formVsto.TabControl.SelectedIndex == 0)
                            _fwComm.pushComboBoxs1(p.valueOf("ID"), p.type, _formVsto.CboCBD);
                        if (_formVsto.TabControl.SelectedIndex == 1)
                            _fwComm.pushComboBox2(p, _formVsto.ComboBoxes2);
                    }
                }
            }
            
        }        
        public string ValidSubID(string s, int index, int Hinhthuc)
        {
            if (_formVsto.LstProblem[index].type != 1)
            {
                MessageBox.Show("Không thể gán phương án câu đúng-sai ở dạng câu này", "Infomation", MessageBoxButtons.OK);
                return string.Empty;
            }
            if (Hinhthuc == 1)
            {
                MessageBox.Show("ID cho phương án câu đúng-sai phải là kiểu trắc nghiệm", "Infomation", MessageBoxButtons.OK);
                return string.Empty;
            }
            if (Hinhthuc != 0) s = Regex.Replace(s, @"[^\[\]0-9.]", "");
            return s;
        }
        private bool ValidID(string ID)
        {
            if (Regex.Match(ID, Resources.ID_pattern).Success) return true;
            if (Regex.Match(ID, Resources.pattern_Cau, RegexOptions.IgnoreCase).Success) return true;
            return false;
        }
        public int typeOfSelection()
        {
            Word.Window window = _formVsto.HostTaskPane?.Window as Word.Window;     //->cần Track cái này!!!!
            if (window == null) return -1;
            
            using (var com = new ComTracker())
            {               
                Word.Selection currSelect = com.Track(window.Selection);
                Range selRange = com.Track(currSelect.Range);
                Word.ContentControl parCC = com.Track(selRange.ParentContentControl);
                
                if (selRange ==null || currSelect == null) return -1;

                //TH1: Click vào 1 điểm: nếu điểm đó thuộc ID ->1; nếu thuộc SubID->5; nếu là 1 điểm tự do ->4
                if (currSelect.Type == Word.WdSelectionType.wdSelectionIP)
                {
                    if (parCC == null || parCC.Range.Text == string.Empty) return 4;
                    if (parCC.Title == "ID" && ValidID(parCC.Range.Text)) return 1;
                    if (parCC.Title.StartsWith("SubID") && Regex.Match(parCC.Range.Text, @"^[abcd][\)\.\>]").Success) return 5;
                }

                //TH2: Chọn 1 vùng: nếu vùng đó là a),b),c),d)->3 (SubID). Nếu vùng đó là 1 vùng tự do ->4
                else
                {
                    var ccs = com.Track(selRange.ContentControls);
                    int ccsCount = ccs.Count;
                    if (ccsCount == 0)
                    {
                        string selText = selRange.Text ?? string.Empty;
                        return Regex.IsMatch(selText, @"^[abcd][\)\.\>]") ? 3 : 4;
                    }
                    // Cũng là chọn 1 vùng mà vùng đó sinh ra khi click 1 row trên Dtv ->0 (hoặc chọn 1 vùng bắt đầu bởi ID trên Word)                    
                    var firstCC = com.Track(ccs[1]);    // Lấy trực tiếp ContentControl đầu tiên (chỉ số trong Word Interop bắt đầu từ 1)
                    string ccTitle = firstCC.Title ?? string.Empty;
                    if (ccTitle == "ID")
                    {
                        var ccRange = com.Track(firstCC.Range);                        
                        if (ValidID(ccRange.Text) && ccRange.Start == selRange.Start)
                        {
                            return 0;
                        }
                    }                   
                }
                return -1;
            }
        }
        public void butt_GanID_Click(object sender, EventArgs e)
        {
            //--------LẤY ID TỪ CÁC COMBOBOX. Không xét comboBox6
            string ID = _fwComm.getIDstring(_formVsto.CboCBD);
            if (ID == string.Empty && _formVsto.CboCBD[5].SelectedIndex!=1)
            {
                MessageBox.Show("ID không hợp lệ", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            /*
            TH1: Item2 = null->Click vào 1 ID hoặc 1 hàng trên bảng: Xem ContentControlOnEnter() và dtv_CellClick()
            TH2: Item2 != null và Item1 >= 0->Item2.Text có dạng a),b),c),d): Click vào 1 phương án của câu Đ - S
            TH3: Item2 != null và Item1 = -1 và Item2 có dạng a),b),c),d): Chọn 1 vùng tự do chứa 1 phương án của câu Đ - S
            TH4: Item2 != null và Item1 = -1 và Item2 là 1 vùng tùy ý*/
            
            Word.Window window = _formVsto.HostTaskPane?.Window as Word.Window;            

            int index;
            using (var com = new ComTracker())
            {
                Word.Selection currSelect = com.Track(window?.Selection);
                Range rgn = com.Track(currSelect.Range);                            //Track 2 đối tượng COM
                Word.ContentControl parcc = com.Track(rgn.ParentContentControl);    //Dùng cho case 5 để tránh leak bộ nhớ
                           
                switch (typeOfSelection())
                {
                    case 0:     //Nếu click vào 1 dòng trên datagridview
                        index = _formVsto.DtvProblem.CurrentCell.RowIndex;
                        _fwComm.update(index, _formVsto.LstProblem, ID); break;
                        
                    case 1:
                        index = _fwComm.IndexOf(rgn.ParentContentControl, _formVsto.LstProblem);
                        _fwComm.update(index, _formVsto.LstProblem, ID); break;                    
                       
                    case 3:
                        index = _fwComm.IndexOf(rgn, _formVsto.LstProblem) - 1;                //index-1 là vị trí của câu Đ-S chứa rgn                                                                      
                        string newID = ValidSubID(ID, index, _formVsto.CboCBD[5].SelectedIndex);
                        if (_formVsto.LstProblem[index].type == 1 && newID != string.Empty)    //Check lại xem nó có phải là câu Đ-S không
                            AddNew("SubID:" + newID, rgn);
                        break;
                    case 4:
                        index = _fwComm.IndexOf(rgn, _formVsto.LstProblem);
                        AddNew("ID:" + ID, rgn);
                        break;
                    case 5:     //Trường hợp gán ID vào 1 SubID đã có                    
                        string text = parcc.Title.Split(':')[1].Trim();                     //Lấy chuỗi ID cũ của subID                    
                        index = _fwComm.IndexOf(rgn, _formVsto.LstProblem) - 1;                //index-1 là vị trí của câu Đ-S chứa rgn        
                        newID = ValidSubID(ID, index, _formVsto.CboCBD[5].SelectedIndex);
                        if (newID != string.Empty)
                        {
                            _formVsto.LstProblem[index].updateTag("SubID", newID, text);       //Gọi method update của Problems
                            parcc.Title = "SubID:" + newID;
                        }
                        break;
                }
            }            
        }
                            
        public void AddNew(string ID, Range rgn )
        {
            Word.ContentControl cc = null;
            Word.ContentControls ccs = null;    //Tập hợp các cc trong _formVsto.Doc
            //Word.Document doc = _formVsto.Doc;
            try
            {                                
                _formVsto.butt_GanID.Tag = ID; 
                //doc = rgn.Document;
                ccs = _formVsto.Doc.ContentControls;
                cc  = ccs.Add(WdContentControlType.wdContentControlText,rgn); //->Chuyển qua sự kiện AfterAdd                         
            }
            catch (Exception ex)
            {
                MessageBox.Show("Không thể tạo ID ở vị trí đã chọn! \nError code:" + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            finally
            {
                if (cc != null) Marshal.ReleaseComObject(cc);   // 1. Dọn thằng con mới tạo
                if (ccs != null) Marshal.ReleaseComObject(ccs); // 2. Dọn thằng collection quản lý
                //if (doc != null) Marshal.ReleaseComObject(doc); // 3. Dọn thằng Document cha
            }
        }

        #region NÚT BẤM TRÊN TABPAGE2, TABPAGE3
        public void butt_GanNguon_Click(object sender, EventArgs e)
        {
            /*int index = _formVsto.dtvProblem.CurrentCell.RowIndex;
            if (index < 0 || index > _formVsto.dtvProblem.RowCount - 1) return;*/
            Problem p = _formVsto.DtvProblem.CurrentRow.DataBoundItem as Problem;
            if (_formVsto.CboRating.SelectedValue!=null) p.updateTag("rating", _formVsto.CboRating.SelectedValue.ToString(), "");
            p.updateTag("nguon", _formVsto.CboNguon.Text, "");
            if (_formVsto.CboNangluc.SelectedValue!=null) p.updateTag("nangluc", _formVsto.CboNangluc.SelectedValue.ToString(), "");
            _formVsto.Doc.Saved = false;
            
        }
        public void butt_XoaNguon_Click(object sender, EventArgs e)
        {
            /*int index = _formVsto.dtvProblem.CurrentCell.RowIndex;
            if (index < 0 || index > _formVsto.dtvProblem.RowCount - 1) return;*/
            Problem p = _formVsto.DtvProblem.CurrentRow.DataBoundItem as Problem;
            p.updateTag("rating", "", "");
            p.updateTag("nguon", "", "");
            p.updateTag("nangluc", "", "");
            foreach (var item in _formVsto.ComboBoxes2)
            {
                item.Text = "";
                item.SelectedIndex = -1;
            }
            _formVsto.Doc.Saved = false;
        }

        public void butt_find_Click(object sender, EventArgs e)
        {
            //Khi chuyển qua Tabpage "Tìm kiếm", nội dung câu hỏi được lưu vào Tag của rtbProblem: Xem _fwComm.setData_RichtextBox
            Range sourceRange = null; // Range của câu gốc đang chọn
            Range duplicateRange = null; // Range của câu trùng tìm thấy (biến X cũ)
            Range checkRange = null;  // Range chạy trong vòng lặp
            Word.Document tmpDoc = null;
            try
            {
                Problem p = _formVsto.rtbProblem.Tag as Problem;
                int index = _fwComm.IndexOf(p, _formVsto.LstProblem);
                if (p == null) return;
                sourceRange = _fwComm.get_Caudan(p, index, _formVsto.LstProblem);
                if (sourceRange == null) return;                
                //------------------------------------------------------------------------------
                tmpDoc = (_formVsto.chkBox2.Checked ? _formVsto.Doc.Application.Documents.Add(Visible: false) : null);
                string findtext = _fwComm.cleanUp(sourceRange, tmpDoc);

                // Lưu ý: Không được cache _formVsto.LstProblem.Count ra biến vì Count sẽ thay đổi khi xóa
                for (int i = 0; i < _formVsto.LstProblem.Count; i++)
                {                    
                    if (i == index) continue;   // Bỏ qua chính nó
                    try
                    {                        
                        checkRange = _fwComm.get_Caudan(_formVsto.LstProblem[i], i, _formVsto.LstProblem);// Lấy Range của câu đang kiểm tra
                        if (checkRange == null) continue;                        
                        string text = _fwComm.cleanUp(checkRange, tmpDoc);  // Lấy text chuẩn để so sánh
                        if (text == findtext)
                        {                            
                            duplicateRange = _fwComm.rgnOfproblem(_formVsto.LstProblem[i], i, _formVsto.LstProblem);  // Lấy vùng chính xác để Select
                            duplicateRange.Select();
                            _formVsto.Doc.ActiveWindow.ScrollIntoView(duplicateRange, true);                            
                            // Ép cửa sổ cuộn để đưa Range này lên trên cùng. Tham số 'true' nghĩa là: Căn mép trên của Range vào mép trên cửa sổ
                            System.Windows.Forms.Application.DoEvents(); // Để tránh UI bị đơ khi cuộn
                            DialogResult dialog = MessageBox.Show(
                                "Tìm thấy " + _formVsto.LstProblem[i].IDText + " có phần dẫn trùng với câu đã chọn!\nBạn có muốn xoá câu này không?",
                                "Tìm câu trùng", MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
                            if (dialog == DialogResult.Yes)
                            {
                                _fwComm.delete(_formVsto.LstProblem[i], i, _formVsto.LstProblem);
                                i--;                    // Khi xóa phần tử i, phần tử i+1 sẽ trôi về vị trí i. Cần lùi i lại 1 đơn vị để vòng lặp sau kiểm tra đúng phần tử đó.                                
                                if (i < index) index--; // Nếu câu bị xóa nằm TRƯỚC câu gốc, index của câu gốc cũng bị thay đổi
                            }
                            if (dialog == DialogResult.Cancel)
                            {                             
                                break;     // Phải thoát vòng lặp để xuống đoạn cleanup bên dưới, KHÔNG ĐƯỢC return;
                            }
                        }
                    }
                    finally
                    {                        
                        if (checkRange != null)// QUAN TRỌNG: Release ngay lập tức range dùng trong vòng lặp
                        {
                            Marshal.ReleaseComObject(checkRange); checkRange = null; // Gán null để an toàn
                        }                        
                        if (duplicateRange != null) // Release duplicateRange sau khi dùng xong (Select xong là bỏ được rồi)
                        {
                            Marshal.ReleaseComObject(duplicateRange);
                            duplicateRange = null;
                        }
                    }
                }
                MessageBox.Show("Kết thúc tìm kiếm!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);            
            }
            catch (Exception ex)
            {
                MessageBox.Show("Có lỗi xảy ra: " + ex.Message);
            }
            finally
            {                               
                if (tmpDoc != null)// Dọn dẹp tổng vệ sinh. Đóng file tạm (Quan trọng nhất)
                {
                    try { tmpDoc.Close(SaveChanges: false); } catch { }
                    Marshal.ReleaseComObject(tmpDoc);
                }
                if (sourceRange != null) Marshal.ReleaseComObject(sourceRange);                
                if (checkRange != null) Marshal.ReleaseComObject(checkRange);   // Check lại lần nữa cho chắc (dù đã release trong loop)
                if (duplicateRange != null) Marshal.ReleaseComObject(duplicateRange);
            }            
        }

        #endregion

        #region LOAD DỮ LIỆU BAN ĐẦU LÊN FORM
        /*Nếu file đã có sẵn ID: Load lên LstProblem+GridBingding. Nếu file ở dạng Câu<n> thì tạo các IDTag rỗng để sau này chèn dữ liệu
         Các thao tác này phải làm trước khi kích hoạt 4 event trên contentcontrol nếu không sẽ bị dẫm lên sự kiện OnEnter */
        public void createListCau(ProgressForm form)
        {
            Regex regexPattern = new Regex(@"^(?:(?<cau>CÂU\s{1,3}\d+[:.)])|(?<het>\-*HẾT\-*[\n\r]$))", RegexOptions.IgnoreCase | RegexOptions.Compiled);                       
            Globals.ThisAddIn.Application.ScreenUpdating = false;         // TẮT CẬP NHẬT MÀN HÌNH (Chống giật & Tăng tốc độ vòng lặp tối đa)
            var doc = _formVsto.Doc;
            if (doc == null) return; // Null Guard: Thất bại an toàn nếu file Word đã đóng

            //--Bug: Xung đột giữa CC và Selection: Nếu trước đó đang chọn 1 Range có chứa 1 contentControl thì việc lập danh sách theo Câu sẽ gặp lỗi khi Add 1 contenControl 
            Word.Window window = _formVsto.HostTaskPane?.Window as Word.Window;
            using (ComTracker com = new ComTracker())
            {
                Word.Selection currSelect = com.Track(window?.Selection);
                currSelect.Collapse(WdCollapseDirection.wdCollapseEnd);
                var parentCC = com.Track(currSelect.ParentContentControl);
                if (parentCC != null)
                {
                    int endpos = currSelect.ParentContentControl.Range.End + 1;
                    int stapos = currSelect.ParentContentControl.Range.Start - 1;
                    if (endpos < doc.Content.End)
                        currSelect.SetRange(endpos, endpos);
                    else
                        currSelect.SetRange(stapos, stapos);
                }
            }
            //-Hết mục xử lý bug
            doc.ConvertNumbersToText();
            using (ComTracker com = new ComTracker())
            {
                Word.Paragraphs pars = com.Track(doc.Paragraphs);                
                int totalParagraphs = pars.Count;    // LẤY COUNT RA NGOÀI để tránh gọi RPC liên tục

                for (int i = 1; i <= totalParagraphs; i++)              // Vì Word index từ 1, ta loop từ 1 đến hết
                {                                        
                    Word.ContentControl cc = null;
                    bool isAddedCC = false;                 // Cờ đánh dấu để xác định CC có được thêm vào CSDL hay không. Nếu không thêm vào, phải release ngay

                    Paragraph par  = com.Track(pars[i]);    // Track ngay Paragraph tại index i (Tạo 1 COM Object)
                    Range parRange = com.Track(par.Range);                 
                    string parText = parRange.Text;         // LƯU TEXT RA BIẾN LOCAL (Tránh gọi parRange.Text nhiều lần)                        

                    if (string.IsNullOrEmpty(parText) || parText.Length < 3)      // Bỏ qua những đoạn rỗng, các đối tượng COM không dùng được giải phóng thủ công
                    {
                        if (parRange != null) com.Release(ref parRange);
                        if (par != null) com.Release(ref par);
                        continue;
                    }

                    Match match = regexPattern.Match(parText);
                    if (match.Success)
                    {
                        if (match.Groups["cau"].Success)    // Check Pattern Câu<n>
                        {
                            parRange.End = parRange.Start + match.Length;       //Lấy đúng Range chứa chuỗi "Câu<n>"
                            parText = parRange.Text;
                            parRange.set_Style(WdBuiltinStyle.wdStyleNormal);   //Dùng "Normal" cũng được nhưng gặp máy Tiếng Đức, TBN thì thua                            
                            form.UpdateProgress(i, totalParagraphs, $"Đang xử lý {parText}...");
                            System.Threading.Thread.Sleep(10);

                            // --- XỬ LÝ KIỂM TRA CONTENT CONTROL. Tạo Range tạm (Duplicate tạo ra COM mới -> Không Track cc)
                            var ccs = com.Track(parRange.ContentControls);
                            if (ccs != null && ccs.Count > 0) cc = ccs[1];
                            com.Release(ref ccs);
                            
                            bool isPlainText = _fwComm.isPlainText(parRange);

                            if (cc == null && !isPlainText)   // Case 1: Lỗi neo vào ảnh/bảng
                            {
                                //Khi dùng Task.Run, void createListCau sẽ chạy trên một luồng nền (Background Thread). Khi luồng nền này gọi MessageBox.Show, Windows sẽ coi hộp thoại đó là một cửa sổ độc lập, không có quan hệ cha-con (Parent-Child) với Form chính (đang chạy trên UI Thread). Do đó, Form chính (hoặc ProgressForm) vẫn giữ quyền ưu tiên hiển thị (Focus) và đè lên MessageBox.
                                //Để khắc phục, bạn cần ép MessageBox phải hiển thị trên UI Thread hoặc khai báo rõ ràng cửa sổ chủ(Owner) của nó.
                                //Cần truy cập vào Form chính để gọi lệnh Invoke.  
                                if (System.Windows.Forms.Application.OpenForms.Count > 0)
                                {
                                    System.Windows.Forms.Application.OpenForms[0].Invoke((System.Action)(() =>
                                    {
                                        MessageBox.Show("Lỗi! " + parText + " được neo vào ảnh hoặc nằm trong bảng!",
                                                        "Warning", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                                    }));
                                }
                            }

                            if (cc != null && cc.Title == "ID" && cc.Tag != null)   // Case 2: Đã là ContentControl ID
                            {
                                Problem p = new Problem(cc);
                                _formVsto.LstProblem.Add(p);
                                isAddedCC = true; // Đánh dấu đã lưu vào CSDL, không Release CC này                                
                            }

                            if (cc == null && isPlainText)                          // Case 3: Tạo mới ContentControl
                            {
                                // Add CC tạo ra COM mới - Bug đã khắc phục. Nếu vẫn lỗi thì dùng cái này parRange.Select();
                                cc = doc.ContentControls.Add(WdContentControlType.wdContentControlText, parRange);
                                cc.Title = "ID";
                                string IDTag = "ID:" + parText + ";SubID:;dayused:;rating:;nangluc:;nguon:;";

                                Problem p = new Problem(cc, IDTag);
                                _formVsto.LstProblem.Add(p);
                                isAddedCC = true; // Đánh dấu đã lưu vào CSDL, không Release CC này
                            }
                        }
                    }
                    if (match.Success && match.Groups["het"].Success) break;    // Check chuỗi "Hết"     
                                                                                // 4. Xử lý ContentControl. Nếu CC đã được ném vào List (Problems giữ) -> KHÔNG Release (để Problems dùng).                                                                              
                    if (cc != null && !isAddedCC) Marshal.ReleaseComObject(cc); // Nếu CC lấy ra nhưng không dùng (Case lỗi hoặc không thỏa mãn đk) -> Release ngay.
                    
                }
            }
            doc.Application.ScreenUpdating = true;
            
        }

        public void createListID(ProgressForm form)
        {
            var doc = _formVsto.Doc;
            if (doc == null) return;  // 1. Validate đầu vào
            using (ComTracker com = new ComTracker())
            {
                Word.ContentControls ccs = com.Track(doc.ContentControls);
                int total = ccs.Count;
                for (int i = 1; i <= total; i++)
                {
                    Word.ContentControl item = null;    // KHAI BÁO ITEM BÊN TRONG VÒNG LẶP. Để mỗi vòng lặp là một biến mới, không liên quan đến vòng trước
                    bool isAddedToList = false;         // Cờ đánh dấu số phận của item
                    try
                    {
                        item = ccs[i]; string tag = item.Tag ?? "";
                        if (item.Type == WdContentControlType.wdContentControlText && item.Title == "ID" && tag.StartsWith("ID:["))
                        {
                            Problem p = new Problem(item);
                            _formVsto.LstProblem.Add(p);
                            isAddedToList = true;       // Đánh dấu: "Em này đã được tuyển, đừng giết em!"
                        }
                        //------Cập nhật tiến trình. Nếu số câu < 100, cần dừng lại để tạo hiệu ứng--
                        form?.UpdateProgress(i, total, $"Đang xử lý ID {i}/{total}...");
                        if (total < 100)
                        {
                            System.Threading.Thread.Sleep(10);
                        }
                    }
                    finally
                    {
                        if (item != null && !isAddedToList) { Marshal.ReleaseComObject(item); }  // Chỉ Release nếu item KHÔNG được thêm vào List (tức là rác/bị bỏ qua)
                        item = null;
                    }                    
                }                    
            }            
            GC.Collect(); GC.WaitForPendingFinalizers();   GC.Collect(); //DEBUG            
        }
        public void UpdateView(List<Problem> data, BindingList<Problem> Binding)
        {
            Binding.RaiseListChangedEvents = false;     // Tắt sự kiện để tránh Grid bị nháy (flicker) khi add nhiều dòng
            Binding.Clear();
            foreach (Problem LstProblem in data) 
                Binding.Add(LstProblem);
            Binding.RaiseListChangedEvents = true;      // Bật lại sự kiện và báo Grid vẽ lại
            Binding.ResetBindings();
        }
        #endregion
        public void Dispose()
        {
            if (_isDisposed) return;            
            _fwComm = null;
            _formVsto = null;       // 3. Cắt đứt tham chiếu về FormVSTO

            _isDisposed = true;
            GC.SuppressFinalize(this);
        }
    }
}
