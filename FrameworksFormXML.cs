using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Office2010.Drawing.Charts;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using IDCollectorAddIn.Properties;
using IDCollectorAddIn.SubFrameworks;
using Microsoft.Office.Interop.Word;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using Word = Microsoft.Office.Interop.Word;
namespace IDCollectorAddIn
{
    internal class FrameworksFormXML
    {
        private readonly FormXML _formXml;
        private readonly XmlHelper _xmlHelper;
        private readonly FrameworksCommon _fwComm = new FrameworksCommon();
        private bool _isDisposed = false;

        // Truyền XmlHelper và formXml từ ngoài vào thông qua Constructor khi FormXML khởi tạo Helper này
        public FrameworksFormXML(FormXML formXml, XmlHelper xmlHelper)
        {
            _formXml = formXml ?? throw new ArgumentNullException(nameof(formXml));
            _xmlHelper = xmlHelper ?? throw new ArgumentNullException(nameof(xmlHelper));
        }
        
        #region THAO TÁC ĐỌC - CHÈN - XÓA FILE TẠM
        private static readonly Regex CauPattern = new Regex(Resources.Cau_pattern, RegexOptions.Compiled | RegexOptions.IgnoreCase);
        public void InsertProblemPreview(XmlProblem problem, List<XmlProblem> allProblems, OpenedDocManager openedDoc, Word.Document doc)
        {
            if (doc == null || problem == null || openedDoc == null || allProblems == null) return;

            string tempFilePath = null;
            using (var com = new ComTracker())
            {
                var app = com.Track(doc.Application);
                Word.Range docContent = com.Track(doc.Content);                
                Range nextCcRange = null;           // Range động. LƯU CC của câu tiếp theo sau khi chèn
                
                Word.Range targetRange = com.Track(docContent.Duplicate);               // targetRange: 1 điểm kề trước câu được chèn. Mặc định là ở cuối file                               
                targetRange.Collapse(Word.WdCollapseDirection.wdCollapseEnd);                                
                int endPos = -1, startPos = -1;     // Biến lưu Range của câu vừa insert vì Thao tác insertFile không tự động giãn Range
                try
                {
                    if (app != null) app.ScreenUpdating = false;        // 1. Xuất câu hỏi ra file tạm bằng Open XML SDK                    
                    tempFilePath = _xmlHelper.ExportProblemToTempDocx(problem, allProblems, openedDoc);
                    if (string.IsNullOrEmpty(tempFilePath) || !File.Exists(tempFilePath)) return;

                    int curIndex = allProblems.IndexOf(problem);        // 2. Tìm câu đầu tiên có Selected == true đứng sau câu hiện tại
                    XmlProblem nextSelectedProblem = (curIndex >= 0)
                        ? allProblems.Skip(curIndex + 1).FirstOrDefault(p => p.Selected && !string.IsNullOrEmpty(p.CcId)) : null;
                    if (nextSelectedProblem != null)
                    {
                        var nextCc = FindContentControlByCcId(doc, nextSelectedProblem.CcId, com);  // Đã track nextCc
                        nextCcRange = com.Track(nextCc?.Range);
                        targetRange = com.Track(nextCcRange?.Duplicate);        //targetRange: 1 điểm kề trước câu được chèn. Phải Duplicate
                        if (targetRange == null) return;
                        targetRange.Collapse(Word.WdCollapseDirection.wdCollapseStart);
                        targetRange.Move(Word.WdUnits.wdCharacter, -1);         // Lùi 1 vị trí để thoát khỏi ContentControl của nextCc                                                                                  
                    }
                    targetRange.InsertParagraphBefore();                        // Trong 2 TH, targetRange khác null và là 1 điểm, phía trên có 1 dòng trống
                    targetRange.Collapse(WdCollapseDirection.wdCollapseEnd);    // Nếu không collape. Nó sẽ chèn trước kí hiệu \r và dính vào câu trên                        
                    startPos = targetRange.End;                                 // Lấy vị trí StartPos trước khi chèn
                    targetRange?.InsertFile(tempFilePath);                      // CHÈN FILE TẠM VÀO VÙNG ĐÃ ĐƯỢC CÔ LẬP                        
                    doc.UndoClear();

                    // XÁC ĐỊNH LẠI MỐC KẾT THÚC SAU KHI CHÈN ĐỂ EXPAND RANGE      
                    endPos = nextSelectedProblem == null?docContent.End: nextCcRange != null ? nextCcRange.Start : -1 ;
                    
                    // TẠO RANGE MỞ RỘNG ÔM TRỌN VÙNG VỪA CHÈN & LẤY CcId & Select*/
                    if (endPos > startPos)
                    {
                        com.Release(ref targetRange);
                        targetRange = com.Track(doc.Range(startPos, endPos));
                        ConvertFirstRowToText(targetRange, doc, com);           // Xóa dòng 1 của bảng (nếu có)-> Đẩy Cc ra 1 paragraph riêng
                        CleanUpperRange(targetRange, doc, com, false);          // Xóa dòng trống phía trên, không chèn thêm dòng trống ở vị trí hiện tại
                        Word.ContentControls ccs = com.Track(targetRange?.ContentControls);

                        targetRange?.Select();
                        var docWindow = com.Track(doc.ActiveWindow);
                        docWindow.ScrollIntoView(targetRange, true);
                        if (ccs != null && ccs.Count > 0)
                        {
                            Word.ContentControl insertedCc = com.Track(ccs[1]);
                            if (insertedCc != null)
                            {
                                problem.CcId = insertedCc.ID; // Cập nhật CcId chuẩn xác!
                            }
                        }                    
                    }                    
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine($"Lỗi InsertProblemPreview: {ex.Message}");
                }
                finally
                {
                    if (!string.IsNullOrEmpty(tempFilePath) && File.Exists(tempFilePath))
                    {
                        try { File.Delete(tempFilePath); } catch { }
                    }
                    if (app != null)
                    {
                        try { app.ScreenUpdating = true; } catch { }
                    }
                }
            }
        }
        /// <summary>
        /// Dọn dẹp các dòng trống phía trên 1 problem. Trả về 1 Range chứa dòng trống ở cuối trang
        /// </summary> 
        private Word.Range CleanUpperRange(Word.Range curRange, Word.Document doc, ComTracker com, bool addEmptyPar = true)
        {
            if (doc == null || com == null || curRange == null) return null;

            Word.Paragraphs pars = com.Track(curRange.Paragraphs);
            Word.Paragraph curPar = com.Track(pars[1]); // Lấy đoạn văn chứa curRange
            com.Release(ref pars);
            if (curPar == null) return null;

            // Hàm cục bộ kiểm tra 1 Range có rỗng hay không (Tái sử dụng code, không viết lại)
            bool IsEmpty(Word.Range r)
            {
                if (r == null) return false;
                string cleanText = r.Text?.Trim('\r', '\n', ' ', '\t');
                Word.InlineShapes inShapes = com.Track(r.InlineShapes);
                Word.ShapeRange shapes = com.Track(r.ShapeRange);
                bool res = string.IsNullOrEmpty(cleanText) && inShapes.Count == 0 && shapes.Count == 0;
                com.Release(ref inShapes); com.Release(ref shapes);
                return res;
            }

            // Kiểm tra xem bản thân curPar có đang là dòng trống hay không
            Word.Range curParRange = com.Track(curPar.Range);
            bool isCurEmpty = IsEmpty(curParRange);
            com.Release(ref curParRange);

            Word.Paragraph prePar = com.Track(curPar.Previous());
            Word.Range Target = null;            
            while (prePar != null)      // Quét ngược để mở rộng phạm vi dải các đoạn văn rỗng liên tiếp phía trên
            {
                Word.Range preRange = com.Track(prePar.Range);
                if (!IsEmpty(preRange))
                {
                    com.Release(ref preRange); com.Release(ref prePar);
                    break;                              // Thoát ngay khi gặp dòng khác trống
                }
                if (Target == null) Target = preRange;  // Giữ lại End của dòng trống kề trên                    
                else
                {
                    Target.Start = preRange.Start;      // Kéo Start lên dòng trống phía trên nữa
                    com.Release(ref preRange);
                }
                Word.Paragraph tmp = com.Track(prePar.Previous());
                com.Release(ref prePar);
                prePar = tmp;
            }
            // Xóa sạch dải dòng trống phía trên (nếu có). 
            if (Target != null)
            {
                Target.Delete(); com.Release(ref Target);
            }

            // Nếu curPar RỖNG -> Tận dụng luôn curPar làm dòng trống duy nhất (Không chèn thêm)
            Word.Range resultRange = null;
            if (isCurEmpty) resultRange = com.Track(curPar.Range);
            else
            {                
                if (addEmptyPar)                                    //Thoát luôn nếu tuy chọn addEmptyPar = false
                {
                    Word.Range pRange = com.Track(curPar.Range);    // Nếu curPar CÓ CHỮ -> Chèn đúng 1 dòng trống kề trước curPar
                    pRange.InsertParagraphBefore();
                    com.Release(ref pRange);
                    Word.Paragraph targetPar = com.Track(curPar.Previous());
                    resultRange = targetPar != null ? com.Track(targetPar.Range) : null;
                    com.Release(ref targetPar);
                }                
            }
            com.Release(ref curPar);
            return resultRange;
        }

        /// <summary>
        /// Chuyển Hàng 1 của Bảng thành văn bản thường (phẳng hóa) bằng ConvertToText của Word Engine.
        /// Tự động dọn sạch ký tự \a, bảo toàn ContentControl và định dạng.
        /// </summary>                
        private void ConvertFirstRowToText(Range range, Word.Document doc, ComTracker com)
        {
            if (range == null) return;                      // Chú ý: range đã track rồi           
            Word.Tables tables = com.Track(range.Tables);
            if (tables.Count == 0) return;                  // range không chứa Bảng -> Bỏ qua                        
            
            Word.Table parentTable = com.Track(tables[1]);  // parentTable: table chứa range            
            Word.Rows rows = com.Track(parentTable.Rows);
            com.Release(ref tables);                         // Không dùng nữa. Release luôn

            int rowCount = rows.Count;
            
            // Nếu Bảng có từ 2 Hàng trở lên -> Tách Bảng tại Hàng 2
            if (rowCount > 1)
            {
                Word.Row row2 = com.Track(rows[2]);
                Word.Range row2Range = com.Track(row2.Range);                       
                row2Range.Select();             // Chọn Hàng 2 và tách Bảng                
                var docApp = com.Track(doc.Application);
                var curSelection = com.Track(docApp.Selection);
                curSelection.SplitTable();

                // 2. Chuyển Bảng 1 (chỉ chứa Hàng 1) thành các đoạn văn thường
                parentTable.ConvertToText(Word.WdTableFieldSeparator.wdSeparateByTabs);

                // XÓA ĐOẠN VĂN RỖNG DƯ THỪA (Sau khi Bảng 1 đã biến thành văn bản phẳng). Chỉ xóa nếu đúng là dòng rỗng (\r hoặc \r\n)
                Word.Paragraph emptyPar = com.Track(curSelection.Paragraphs[1]);
                var emptyParRange = com.Track(emptyPar?.Range);
                if (emptyParRange != null)
                {
                    string text = emptyParRange.Text;
                    if (text == "\r" || text == "\n" || text == "\r\n") emptyParRange.Delete();
                }
                com.Release(ref emptyPar);
            }            
        }

        private Word.Range GetRangeOf(XmlProblem problem, List<XmlProblem> allProblems, Word.Document doc, ComTracker com)
        {
            if (doc == null || problem == null || allProblems == null || com == null || string.IsNullOrEmpty(problem.CcId)) return null;

            // Lấy StartPos: Vị trí bắt đầu của ID trên problem
            int curIndex = allProblems.IndexOf(problem);
            if (curIndex == -1) return null;                                    
            Word.ContentControl curCc = FindContentControlByCcId(doc, problem.CcId, com);   //Đã track curCC                        
            //ConvertFirstRowToText(curCc, problem.CcId, doc, com);     // CHUẨN HÓA: Nếu nằm trong Bảng -> Đẩy ra đoạn văn ngoài Bảng            
            Word.Range curCcRange = com.Track(curCc?.Range);            
            int startPos = curCcRange != null ? curCcRange.Start : -1;

            // 4. LẤY ENDPOS: Vị trí Start của câu liền sau. Việc xác định câu liền sau được dựa vào CcId (ID của CC được Word cấp)
            int endPos = -1;
            var nextSelected = allProblems.Skip(curIndex + 1).FirstOrDefault(p => !string.IsNullOrEmpty(p.CcId));
            if (nextSelected != null)
            {
                ContentControl nextCc = FindContentControlByCcId(doc, nextSelected.CcId, com);
                // ConvertFirstRowToText(nextCc, nextSelected.CcId, doc, com);                  // Nếu câu kế tiếp cũng nằm trong Bảng -> Đẩy ra ngoài Bảng luôn
                Word.Range nextRange = com.Track(nextCc?.Range);
                endPos = nextRange != null ? nextRange.Start -1 : -1;      //ENDPOS: Vị trí Start của câu liền sau (nếu có). Phải -1 để thoát khỏi CC
            }
            else // Không có câu sau -> Mốc kết thúc ở cuối Document
            {
                Range docContent = com.Track(doc.Content);
                endPos = docContent.End;
                /*Word.Range endRange = CleanUpperRange(doc.Content,doc, com);
                if (endRange != null)
                {
                    endPos = endRange.Start;
                    com.Release(ref endRange);
                }*/
            }
            return (startPos >= 0 && endPos > startPos) ? com.Track(doc.Range(startPos, endPos)) : null;            
        }
            
        /*private Word.Range GetRangeOf(XmlProblem problem, List<XmlProblem> allProblems, Word.Document doc, ComTracker com)
        {
            if (doc == null || problem == null || allProblems == null || com == null) return null;
            int curIndex = allProblems.IndexOf(problem);
            if (curIndex == -1) return null;            
            var curCc = FindContentControlByCcId(doc, problem.CcId, com);   
            var targetRange = com.Track(curCc?.Range);  // Tận dụng ComTracker(null) an toàn nhờ toán tử curCc?.Range
            com.Release(ref curCc);                     // Lấy Range xong giải phóng ngay curCc để dọn đệm
            
            if (targetRange == null) return null;       // Nếu không tìm thấy ContentControl của câu hiện tại trên Word -> Trả về null an toàn

            // Tìm câu Selected đầu tiên đứng sau câu hiện tại
            XmlProblem nextSelectedProblem = (curIndex >= 0)
                ? allProblems.Skip(curIndex + 1).FirstOrDefault(p => p.Selected && !string.IsNullOrEmpty(p.CcId)) : null;

            if (nextSelectedProblem != null)
            {
                var nextCc = FindContentControlByCcId(doc, nextSelectedProblem.CcId, com);
                if (nextCc != null)
                {
                    var nextCcRange = com.Track(nextCc.Range);
                    if (nextCcRange != null)
                    {                        
                        targetRange.End = nextCcRange.Start;    // Mốc End đặt chính xác tại Start của câu sau (không trừ 1)
                    }
                    com.Release(ref nextCcRange);
                    com.Release(ref nextCc);
                }
                else
                {                    
                    return null;    // Có câu kề sau được chọn nhưng CC không tồn tại trên Word -> Trả null để tránh thao tác nhầm
                }
            }
            else // Nếu phía sau không có câu nào được chọn -> Lấy mốc đến cuối Document
            {
                var endRange = CleanAndGetLastRange(doc, com); // Đã com.Track sẵn bên trong hàm
                if (endRange != null)
                {
                    targetRange.End = endRange.Start;
                }
                com.Release(ref endRange);
            }

            return (targetRange.Start < targetRange.End) ? targetRange : null;
        }*/
        /// <summary>
        /// Tìm ContentControl trên Word dựa trên CcId (ID do Word cấp runtime)
        /// </summary>
        private Word.ContentControl FindContentControlByCcId(Word.Document doc, string targetCcId, ComTracker com)
        {
            if (doc == null || string.IsNullOrEmpty(targetCcId)) return null;

            Word.ContentControls ccs = com.Track(doc.ContentControls);
            if (ccs == null) return null;
            int count = ccs.Count;
            for (int i = 1; i <= count; i++)
            {
                Word.ContentControl cc = com.Track(ccs[i]);
                if (cc != null && string.Equals(cc.ID, targetCcId, StringComparison.OrdinalIgnoreCase))
                {
                    return cc;  // cc sẽ được com.Track, hàm cha sử dụng và giải phóng tự động khi hết khối using
                }
                com.Release(ref cc);
            }
            return null;
        }
        
        public void RemoveProblemIfUnselected(XmlProblem problem, List<XmlProblem> allProblems, Word.Document doc)
        {
            if (doc == null || problem == null || string.IsNullOrEmpty(problem.CcId)) return;
                        
            using (var com = new ComTracker())
            {
                var app = com.Track(doc.Application);
                if (app != null) app.ScreenUpdating = false;                
                try
                {                   
                    var targetRange = GetRangeOf(problem, allProblems, _formXml.Doc, com);  //targetRange đã được Track
                    targetRange?.MoveStart(WdUnits.wdCharacter, -1);                 // Lùi 1 vị trí để thoát khỏi ContentControl của nextCc                     
                    targetRange?.Delete(); // XÓA SẠCH PHẦN THÂN CÒN LẠI TỪ STARTPOS ĐẾN ENDPOS
                    targetRange?.Select();
                    problem.CcId = string.Empty;
                    problem.updateTag("ID", problem.IdText);
                    doc.UndoClear();    // XÓA SẠCH BỘ NHỚ UNDO CỦA WORD (Giải phóng RAM WINWORD.EXE lập tức)
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine($"Lỗi RemoveProblemIfUnselected: {ex.Message}");
                }
                finally
                {
                    if (app != null)
                    {
                        try { app.ScreenUpdating = true; } catch { }
                    }
                }
            }
        }
        #endregion
        
        #region THAO TÁC TRÊN DATAGRIDVIEW
        /// <summary>
        /// 1. Ép DataGridView lưu giá trị CheckBox ngay khi nhấp chuột (không đợi rời ô)
        /// </summary>
        public void DtvProblem_CurrentCellDirtyStateChanged(object sender, EventArgs e)
        {
            var grid = _formXml.DtvProblem;
            if (grid.IsCurrentCellDirty && grid.CurrentCell is DataGridViewCheckBoxCell)
            {
                // CommitEdit-> Lưu giá trị tức thời khi click checkBox vào XmlProblem.Selected -> kích hoạt CellValueChanged. KHÔNG gọi grid.EndEdit() ở đây vì sẽ làm mất Edit Mode của ô!
                grid.CommitEdit(DataGridViewDataErrorContexts.Commit);
            }
        }
        /// <summary>
        /// 2. Xử lý khi thuộc tính Selected của problem vừa thay đổi (Check / Uncheck)
        /// </summary>
        public void DtvProblem_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0 || e.ColumnIndex < 0 || !_formXml.IsDocx) return;
            var grid = _formXml.DtvProblem;

            if (grid.Columns[e.ColumnIndex].Name == "Selected")
            {
                var problem = grid.Rows[e.RowIndex].DataBoundItem as XmlProblem;
                if (problem == null) return;

                if (problem.Selected)   // Nếu tick Chọn và chưa hiển thị trên Word -> Chèn chính thức
                {
                    if (string.IsNullOrEmpty(problem.CcId))
                    {
                        InsertProblemPreview(problem, _formXml.LstProblem, _formXml.OpenedDoc, _formXml.Doc);
                    }
                }
                else
                {
                    if (!string.IsNullOrEmpty(problem.CcId))    // Nếu bỏ tick -> Xóa ngay khỏi Word
                    {
                        RemoveProblemIfUnselected(problem, _formXml.LstProblem, _formXml.Doc);
                    }
                }
            }
        }

        /// <summary>
        /// Khi click một dòng: Nếu chưa tick chọn -> Insert Preview. Nếu đã tick -> Select. Do đó ở thao tác click, ta luôn có 1 Selection giữ Range câu hỏi
        /// </summary>
        public void DtvProblem_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0 || e.ColumnIndex < 0 || !_formXml.IsDocx) return;
            var grid = _formXml.DtvProblem;
            if (grid.Columns[e.ColumnIndex].Name == "Selected") return;  // Nếu người dùng click trực tiếp vào cột Checkbox, để CurrentCellDirtyStateChanged xử lý

            // Nếu câu chưa được tick VÀ chưa có trên Word -> Chèn Preview tạm thời. 
            var problem = grid.Rows[e.RowIndex].DataBoundItem as XmlProblem;
            if (problem == null) return;
            if (!problem.Selected && string.IsNullOrEmpty(problem.CcId))
            {                
                InsertProblemPreview(problem, _formXml.LstProblem, _formXml.OpenedDoc, _formXml.Doc);                
            }            
            string ID = problem.DisplayID;
            _fwComm.pushComboBoxs1(ID, problem.Type, _formXml.CboCBD);
        }
        /// <summary>
        /// 4. Khi rời hẳn sang HÀNG KHÁC: Nếu hàng cũ không được tick chọn -> Xóa bản Preview tạm khỏi Word
        /// </summary>
        public void DtvProblem_RowLeave(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0 || !_formXml.IsDocx) return;

            var problem = _formXml.DtvProblem.Rows[e.RowIndex].DataBoundItem as XmlProblem;
            if (problem == null) return;

            if (!problem.Selected && !string.IsNullOrEmpty(problem.CcId))
            {
                RemoveProblemIfUnselected(problem, _formXml.LstProblem, _formXml.Doc);
            }
        }
        // Rời khỏi dòng: Nếu câu này KHÔNG được tick chọn mà đang có bản Preview (CcId khác rỗng) -> Xóa khỏi Word
        #endregion

        #region THAO TÁC GÁN ID
        
        
        public void butt_GanID_Click(object sender, EventArgs e)
        {
            //--------LẤY ID TỪ CÁC COMBOBOX. Không xét comboBox_Hinhthuc
            string ID = _fwComm.getIDstring(_formXml.CboCBD);
            if (ID == string.Empty && _formXml.CboCBD[5].SelectedIndex != 1)
            {
                MessageBox.Show("ID không hợp lệ", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            /*
            TH1: Item2 = null->Click vào 1 ID hoặc 1 hàng trên bảng: Xem ContentControlOnEnter() và dtv_CellClick()
            TH2: Item2 != null và Item1 >= 0->Item2.Text có dạng a),b),c),d): Click vào 1 phương án của câu Đ - S
            TH3: Item2 != null và Item1 = -1 và Item2 có dạng a),b),c),d): Chọn 1 vùng tự do chứa 1 phương án của câu Đ - S
            TH4: Item2 != null và Item1 = -1 và Item2 là 1 vùng tùy ý*/            
            int index, typeOfSelection = -1;
            using (var com = new ComTracker())
            {
                Word.Window window = com.Track(_formXml.HostTaskPane?.Window as Word.Window);
                if (window == null) return;
                Word.Selection currSelect = com.Track(window?.Selection);
                typeOfSelection = _fwComm.typeOfSelection(currSelect);            
                
                Range rgn = com.Track(currSelect.Range);                            //Track 2 đối tượng COM
                Word.ContentControl parcc = com.Track(rgn.ParentContentControl);    //Dùng cho case 5 để tránh leak bộ nhớ

                switch (typeOfSelection)
                {
                    case 0:     //Nếu click vào 1 dòng trên datagridview
                        index = _formXml.DtvProblem.CurrentCell.RowIndex;
                        //_fwComm.update(index, _formXml.LstProblem, ID); 
                        XmlProblem p = _formXml.LstProblem[index];
                        var cc = FindContentControlByCcId(_formXml.Doc, p.CcId, com);   //cc đã được Track trong hàm FindContentControlByCcId
                        p.updateTag("ID", ID, cc);
                        break;

                        /*case 1:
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
                            break;*/
                }
            }
        }
        #endregion

        #region CÁC NÚT BẤM TRÊN THANH CÔNG CỤ                        
        public void SaveCurrentEditedProblem()
        {
            if (!_formXml.IsDocx || _formXml.DtvProblem?.CurrentRow == null) return;

            var problem = _formXml.DtvProblem.CurrentRow.DataBoundItem as XmlProblem;
            if (problem == null || string.IsNullOrEmpty(problem.CcId)) return;

            Word.Document doc = _formXml.Doc;
            if (doc == null) return;

            string tempEditedPath = Path.Combine(Path.GetTempPath(), $"Edited_{Guid.NewGuid():N}.docx");

            using (var com = new ComTracker())
            {
                var app = com.Track(doc.Application);
                try
                {
                    if (app != null) app.ScreenUpdating = false;

                    // 1. Lấy Range ôm trọn câu hỏi
                    Word.Range editRange = GetRangeOf(problem, _formXml.LstProblem, doc, com);
                    if (editRange == null) return;
                    editRange.MoveStart(Word.WdUnits.wdCharacter, -1);

                    // 2. Nhờ chính Word xuất vùng này thành 1 file .docx tạm chuẩn Schema 100%
                    editRange.ExportFragment(tempEditedPath, Word.WdSaveFormat.wdFormatXMLDocument);

                    // 3. Cập nhật vào cấu trúc XML trên RAM bằng DocumentBuilder
                    bool updated = _xmlHelper.UpdateBodyProblemFromFile(
                    problem, _formXml.LstProblem, _formXml.OpenedDoc, tempEditedPath, out string schemaError);

                    if (updated)
                    {
                        problem.Selected = true; // Giữ câu hỏi lại trên Word, tránh bị RowLeave xóa hoặc reset Tag
                        _formXml.DtvProblem.InvalidateRow(_formXml.DtvProblem.CurrentRow.Index);
                    }
                    else if (!string.IsNullOrEmpty(schemaError))
                    {
                        MessageBox.Show(
                            $"Phát hiện lỗi Schema! Hệ thống đã tự động hủy bỏ (Rollback) để bảo vệ dữ liệu trên RAM:\n\n{schemaError}",
                            "Rollback bảo vệ XML", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    }

                    string ramPreviewText = _formXml.OpenedDoc.GetOrOpenDocument(problem.FileIndex).MainDocumentPart.Document.Body.InnerText;
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine($"Lỗi SaveCurrentEditedProblem: {ex.Message}");
                }
                finally
                {
                    if (File.Exists(tempEditedPath))
                    {
                        try { File.Delete(tempEditedPath); } catch { }
                    }
                    if (app != null)
                    {
                        try { app.ScreenUpdating = true; } catch { }
                    }
                }
            }
        }
        #endregion

    }
}
