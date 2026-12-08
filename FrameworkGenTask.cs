using IDCollectorAddIn.Properties;
using IDCollectorAddIn.SubForms;
using Microsoft.Office.Interop.Word;
//using Microsoft.Office.Tools.Word;
using System;
using System.Collections;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Linq.Expressions;
using System.Net.NetworkInformation;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Windows.Forms;
using Word = Microsoft.Office.Interop.Word;
namespace IDCollectorAddIn
{
    public class FrameworkGenTask : IDisposable
    {        
        public List<Range> original { get; set; } = new List<Range>();  //original được truyền vào từ bên ngoài
        public List<int> lengthID   { get; set; } = new List<int>();    //lengthID được truyền vào từ bên ngoài
        public int[] Count          { get; set; } = new int[4];         //Count được truyền vào từ bên ngoài
        public int choice {  get; set; }                                //choice được truyền vào từ bên ngoài
        public Range outerRange { get; set; }

        public string ExamCode;
        public string savepath;


        private Random srand = new Random();                //Rand seed dùng cho hàm Shuffle các SubID
        private string[] answerTable;       //Lưu chuỗi đáp án các câu hỏi, dấu "*" ngăn cách giữa các câu
        private List<Range> solving = new List<Range>();    //Lưu lời giải các câu, câu không có lời giải thì add null

        private readonly string[] S1 = new string[4] { "PHẦN I: ", "\rPHẦN II: ", "\rPHẦN III: ", "\rPHẦN IV: " };
        private readonly string[] S2 = new string[4] { "Câu trắc nghiệm nhiều phương án lựa chọn. ", "Câu trắc nghiệm đúng sai. ", "Câu trắc nghiệm trả lời ngắn. ", "Câu tự luận. " };
        
        private bool shuffle_LstProblem, shuffle_sub, insert_PageHeader;
        
        public void insertPageHeader(Word.Document Doc)
        {
            Range rgn = Doc.Content;
            rgn.Collapse(WdCollapseDirection.wdCollapseStart);
            
            int totalPages = Doc.ComputeStatistics(Word.WdStatistic.wdStatisticPages);
            string[] tieude = Properties.Settings.Default.pageHeader.Split(';');
            
            Tables tables = rgn.Tables;
            Table tbl = tables.Add(rgn, 2, 2);
            Range tblRange = tbl.Range;
            ParagraphFormat paragraphFm = tblRange.ParagraphFormat;
            paragraphFm.Alignment = Microsoft.Office.Interop.Word.WdParagraphAlignment.wdAlignParagraphCenter;
            if (paragraphFm!=null) Marshal.ReleaseComObject(paragraphFm);
            if (tblRange!=null) Marshal.ReleaseComObject(tblRange);

            tbl.AllowAutoFit = false;
            tbl.AutoFitBehavior(Microsoft.Office.Interop.Word.WdAutoFitBehavior.wdAutoFitContent);

            for (int row = 1; row <= 2; row++)
            {
                for (int col = 1; col <= 2; col++)
                {
                    Cell currentCell = tbl.Cell(row, col);
                    Range cellRange = currentCell.Range;
                    if (row == 1 && col == 1) cellRange.Text = $"{tieude[0]}\r{tieude[1]}\rĐề thi có {totalPages} trang";
                    if (row == 2 && col == 1) cellRange.Text = "Họ và tên học sinh:.................................................. Số báo danh:............";
                    if (row == 1 && col == 2) cellRange.Text = $"{tieude[2]}\rNĂM HỌC: {tieude[3]}\rMÔN: {tieude[4]}";
                    if (row == 2 && col == 2) cellRange.Text = $"Mã đề: {ExamCode}";
                    if (row == 1 && col == 1)
                    {
                        for (int i = 2; i <= 3; i++)
                        {
                            Paragraph par = cellRange.Paragraphs[i];    //paragraph[1] ="SO GD&DT ..." -> in đậm, paragraph[2], paragraph[3]: in thường
                            Range parRange = par.Range;
                            Word.Font parFont = parRange.Font;
                            parFont.Bold = 0;
                            if (parFont != null) Marshal.ReleaseComObject(parFont);
                            if (parRange != null) Marshal.ReleaseComObject(parRange);
                            if (par != null) Marshal.ReleaseComObject(par);
                        }
                    }
                    if (row == 2 && col == 1)
                    {
                        currentCell.PreferredWidthType = Microsoft.Office.Interop.Word.WdPreferredWidthType.wdPreferredWidthPoints;
                        float widthInPoints = Doc.Application.CentimetersToPoints(15f); //Đặt độ rộng ô (2;1) là 14cm
                        currentCell.SetWidth(widthInPoints, Microsoft.Office.Interop.Word.WdRulerStyle.wdAdjustFirstColumn);
                        ParagraphFormat paraFmt = cellRange.ParagraphFormat;
                        paraFmt.Alignment = Microsoft.Office.Interop.Word.WdParagraphAlignment.wdAlignParagraphLeft;
                        if (paraFmt != null) Marshal.ReleaseComObject(paraFmt);
                    }
                            
                    if (cellRange != null) Marshal.ReleaseComObject(cellRange);
                    if (currentCell != null) Marshal.ReleaseComObject(cellRange);   //Xong ô currentCell
                }
            }
            if (tbl != null) Marshal.ReleaseComObject(tbl);
            if (tables != null) Marshal.ReleaseComObject(tables);   //Xong việc thì dọn các bảng sinh ra
            if (rgn != null) Marshal.ReleaseComObject(rgn);
        }
        public void CreateTask(ProgressForm form)
        {
            shuffle_LstProblem = (choice >> 2 & 1) == 1; shuffle_sub = (choice >> 3 & 1) == 1; insert_PageHeader = (choice >> 1 & 1) == 1;
            Word.Document Doc = null;
            answerTable = new string[3];
            if (shuffle_LstProblem)               //Xáo các câu hỏi trong mỗi phần
            {
                var combinedList = original.Zip(lengthID, (a, b) => (a, b)).ToList();   //Ghép list original và lengthID lại trước khi xáo
                int L = 0, R = 0;
                for (int i = 0; i < Count.Length; i++)
                {
                    R = L + Count[i] - 1;
                    Shuffle(combinedList, L, R);    //Xáo mỗi phần
                    L += Count[i];
                }
                for (int i = 0; i < combinedList.Count; i++)    //Trả lại kết quả                
                    (original[i],lengthID[i]) = combinedList[i];                                    
            }

            try
            {
                Word.Application wordApp = Globals.ThisAddIn.Application;
                Doc = wordApp.Documents.Add(Visible : false); // Tắt cập nhật màn hình để chạy nhanh hơn                    
                Word.PageSetup pSetup = Doc.PageSetup;              
                pSetup.Orientation = WdOrientation.wdOrientPortrait;
                pSetup.HeaderDistance = wordApp.CentimetersToPoints(1f);
                pSetup.FooterDistance = wordApp.CentimetersToPoints(1.2f);
                pSetup.LeftMargin = wordApp.CentimetersToPoints(1.5f);                
                pSetup.RightMargin = wordApp.CentimetersToPoints(1.5f);                
                pSetup.TopMargin = wordApp.CentimetersToPoints(1f);                
                pSetup.BottomMargin = wordApp.CentimetersToPoints(1.5f);
                if (pSetup != null) Marshal.ReleaseComObject(pSetup);   // Đặt định dạng PageSetup xong thì Realease luôn


                /*CHÉP DỮ LIỆU TỪ CSDL->SETPARTS VÀ ĐỊNH DẠNG CÁC CÂU TN, CÂU Đ - S*/

                /*Quy trình tạo 1 câu:  (1) Chép câu từ original vào cuối Doc, nếu đó là câu đầu tiên, chèn Header của phần tương ứng vào ; 
                 *                      (2) setparts(Range của câu, loại câu, chiều dài của ID), trong hàm này ta làm luôn 2 việc là lấy đáp án + tô màu ID và subID
                 *                      (3) đổi Text của parts[0] thành Câu ...
                 *                      (4) format_ID: - Biến mỗi subID thành 1 dòng; Xáo các phương án (nếu có tuỳ chọn); Căn các subID theo tabStop
                 *                      (5) Xoá nguồn của các câu
                 */
                int total = original.Count + 1; int now = 0;
                int idx = 0; int partsIdx = 0;   //idx: STT trên original; partsIdx: STT của phần đang xử lý
                Range rgn = null;
                Range[] parts;
                try
                {
                    for (int type = 0; type < Count.Length; type++)
                    {
                        for (int i = 0; i < Count[type]; i++)
                        {
                            rgn = Doc.Content;
                            if (i == 0) InsertPartsHeader(rgn, partsIdx++, type, Count[type]);  //Với câu đầu tiên trong mỗi phần, partsIdx tăng thêm 1 để sinh ra các chuỗi "Phần I, II,...
                            rgn.Collapse(WdCollapseDirection.wdCollapseEnd);
                           
                            Word.Range rgnFmt = original[idx].FormattedText;        // Xử lý COM ngầm của FormattedText
                            rgn.FormattedText = rgnFmt;
                            Marshal.ReleaseComObject(rgnFmt);
                            
                            parts = setpartsOnproblem(rgn, type, lengthID[idx++]);  // parts[0] = Doc.Range(start, start + lengthID[idx++]);                            
                            
                            if (parts[0] != null)
                            {
                                Range tmp = parts[0].Duplicate;
                                ShapeRange shape = tmp.ShapeRange;
                                for(int k = 0; k < shape.Count ; k++)                                
                                    {
                                    tmp.Start++; tmp.End++;
                                    }
                                tmp.Text = "Câu " + (i + 1).ToString() + ":";
                                parts[0].End = tmp.End;
                                Marshal.ReleaseComObject(tmp);
                                if (shape!=null) Marshal.ReleaseComObject(shape);
                            }
                                                            
                            //Phần phức tạp nhất: Biến mỗi subID thành 1 dòng; Xáo phương án (tuỳ chọn); Tô màu câu và SubID; Lấy bảng đáp án; Căn các subID theo tabStop
                            format_ID(parts, type);

                            deleteNguon(parts);
                            if (choice > 0 && parts[7] != null) parts[7].Delete();  // Xóa range chứa đáp án. Điều này phải làm với mọi choice > 0

                            //----- Do CreateTask() đang chạy ở luồng chính, nên ta cần Refresh progressbar --------
                            form?.UpdateProgress(i, total, $"Đang xử lý câu {++now}/{total}...");

                            /*if (form != null)
                            {
                                int percentage = (int)(((double)(++now) / total) * 100); 
                                form.UpdateProgress(percentage);
                                form.Refresh(); System.Windows.Forms.Application.DoEvents();
                            }      */

                            if (rgn != null) Marshal.ReleaseComObject(rgn);                 // Dọn rác COM của rgn sau mỗi vòng lặp
                            foreach (var part in parts)                                     // Xoá mảng parts của câu hiện tại. Do vậy, mọi thao tác trên các parts
                                if (part != null) Marshal.ReleaseComObject(part);           // sau bước này đều không thể thực hiện được
                            parts = null;
                        }
                    }                    
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Lỗi khi xử lý Câu {idx}. Mã lỗi: " + ex.Message);
                }

                //Sau khi insert tất cả các câu được chọn, ta lập các bảng đáp án và ghi lời giải của các câu (nếu có)
                //
                if (outerRange != null)
                {
                    outerRange.FormattedText = Doc.Content.FormattedText;
                    Doc.Close(SaveChanges:false);
                    Marshal.ReleaseComObject(Doc);      // Giải phóng biến Doc, ngắt kết nối đến cái đề đang hiển thị
                    Doc = null;
                    return;
                }

                //1. INSERT chuỗi "HẾT"
                rgn = Doc.Content;
                rgn.Collapse(WdCollapseDirection.wdCollapseEnd);        // Collapse ngay để trành bị lỗi format toàn cục         
                rgn.InsertAfter("\r-HẾT-\r");                           // Nên có \r để tách biệt với câu trên
                Word.ParagraphFormat paraFormat = rgn.ParagraphFormat;  // Đặt tên cho ParagraphFormat
                paraFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                if (rgn != null) Marshal.ReleaseComObject(rgn);         // Dọn rác ngay
                if (paraFormat != null) Marshal.ReleaseComObject(paraFormat);
                                
                if (choice == 0) return;                                // Nếu choice==0 (Xuất ra đề thô) thì thoát luôn tại đây

                if (insert_PageHeader)
                {
                    insertPageHeader(Doc);
                    insertPageFooter(Doc);
                }

                //2. INSERT chuỗi "Bảng đáp án"
                rgn = Doc.Content;
                rgn.Collapse(WdCollapseDirection.wdCollapseEnd);        
                paraFormat = rgn.ParagraphFormat;                       // Tách ParagraphFormat ra biến riêng    
                Word.Font rgnFont = rgn.Font;                           // Tách Font ra biến riêng
                
                rgn.InsertAfter("BẢNG ĐÁP ÁN\r"); paraFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphLeft;
                rgnFont.Bold = 1; rgnFont.Color = WdColor.wdColorOrange;
                if (paraFormat != null) Marshal.ReleaseComObject(paraFormat);   // Dọn rác sau mỗi tác vụ
                if (rgnFont != null) Marshal.ReleaseComObject(rgnFont);
                if (rgn != null) Marshal.ReleaseComObject(rgn);
                                
                int sum = 0;
                string[] S = new string[4] { "\rPHẦN I:\r", "\rPHẦN II:\r", "\rPHẦN III:\r", "\rPHẦN IV:\r" };
                
                for (int type = 0; type < 4; type++)
                {
                    // INSERT chuỗi "PHẦN ..."
                   if (type<3 && answerTable[type] != null)
                    {
                        rgn = Doc.Content;
                        rgn.Collapse(WdCollapseDirection.wdCollapseEnd);
                        rgnFont = rgn.Font;               // Tách Font ra biến riêng
                        rgn.InsertAfter(S[type]); rgn.Font.Bold = 1; rgn.Font.Color = WdColor.wdColorAutomatic;
                        if (rgnFont != null) Marshal.ReleaseComObject(rgnFont);
                        if (rgn != null) Marshal.ReleaseComObject(rgn);
                    //3. Tạo bảng đáp án
                        rgn = Doc.Content;
                        rgn.Collapse(WdCollapseDirection.wdCollapseEnd);
                        createAnserTables(rgn, answerTable[type], type);
                        if (rgn != null) Marshal.ReleaseComObject(rgn);             // Dọn rác sau mỗi tác vụ
                    }
                                        
                    //--Tạo phần lời giải ngay dưới bảng đáp án
                    rgn = Doc.Content;
                    rgnFont = rgn.Font;
                    rgn.Collapse(WdCollapseDirection.wdCollapseEnd);
                    for (int j = 0; j < Count[type]; j++)
                        if (solving[j + sum] != null)
                        {
                            Range tmp = solving[j + sum].Duplicate;
                            var regex = Regex.Match(tmp.Text, @"^([ \t\n\r]*(LỜI\s*GIẢI|GIẢI|HƯỚNG\s*DẪN)(?:\s*:|\s*[\r\n\v]+|\s*$))", RegexOptions.IgnoreCase);
                            tmp.Start += regex.Length;
                            //Vì chỉ chép nội dung của chuỗi lời giải, nên ta cần nhảy ra phía sau chuỗi "Lời giải". Trong quá trình xử lý subID, nó có thể gắn thêm 1 kí tự \r\n vào trước nên ta bổ sung thêm
                            rgn.InsertAfter($"\rCâu {j + 1}:");
                            Word.Font titleFont = rgn.Font;                     // Đặt tên cho đối tượng Font của chuỗi "Câu .." và phải dọn nó ngay
                            titleFont.Bold = 1; titleFont.Color = WdColor.wdColorBlue;
                            if (titleFont != null) Marshal.ReleaseComObject(titleFont);
                            rgn.Collapse(WdCollapseDirection.wdCollapseEnd);
                            rgn.FormattedText = tmp.FormattedText;              // Chép phần lời giải xuống
                            rgn.Collapse(WdCollapseDirection.wdCollapseEnd);

                            solving[j + sum].Delete();                          // Xoá phần lời giải ở trên    
                            if (tmp != null) Marshal.ReleaseComObject(tmp);     // Dọn rác do mảng tmp (là Duplicate của solving). Mảng solving sẽ được dọn cuối cùng
                        }
                    if (rgnFont != null) Marshal.ReleaseComObject(rgnFont);     // Dọn rác
                    if (rgn != null) Marshal.ReleaseComObject(rgn);               
                    sum += Count[type];
                }
                formatPage(Doc);
                
                if (!string.IsNullOrWhiteSpace(savepath) && Directory.Exists(savepath))
                {
                    try
                    {
                        string path = Path.Combine(savepath, ExamCode);
                        Doc.SaveAs2(FileName: path, FileFormat:Word.WdSaveFormat.wdFormatXMLDocument);  //Lưu ở dạng docx
                        Doc.Close();
                        Marshal.ReleaseComObject(Doc);      // Giải phóng biến Doc, ngắt kết nối đến cái đề đang hiển thị
                        Doc = null;
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show("Không thể lưu file. Lỗi:\n" + ex.Message, "Lỗi");
                    }
                }
            }            
            finally
            {                
                if (Doc != null)
                {
                    Doc.ActiveWindow.Visible = true;    // Active cửa số chứa đề đã được xử lý
                    Doc.ActiveWindow.SetFocus();
                    Marshal.ReleaseComObject(Doc);      // Giải phóng biến Doc, ngắt kết nối đến cái đề đang hiển thị
                }
            }
            // Lặp lại dòng này 2 lần nữa để đảm bảo dọn sạch RCW (do tính chất dọn dẹp 2 thế hệ của COM)
            GC.Collect(); GC.WaitForPendingFinalizers();           
            GC.Collect(); GC.WaitForPendingFinalizers();
        }
        #region ĐỊNH DẠNG TRANG. CHÈN HEADER-FOOTER        

        public void insertPageFooter(Word.Document doc)
        {
            object missing = System.Reflection.Missing.Value;

            // Khai báo rõ ràng TẤT CẢ các đối tượng COM
            Word.Sections sections = null;
            Word.Section firstSection = null;
            Word.HeadersFooters footers = null;
            Word.HeaderFooter primaryFooter = null;
            Word.Range footerRange = null;
            Word.Fields fields = null;
            Word.Field pageField = null;
            Word.Field numPagesField = null;
            Word.Range insertRange = null; // Tọa độ chèn tuyệt đối
            Word.ParagraphFormat paragraphFormat = null;

            try
            {
                sections = doc.Sections;
                firstSection = sections[1];
                footers = firstSection.Footers;
                primaryFooter = footers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary];

                // 1. Xóa sạch Footer cũ và chèn chữ ban đầu
                footerRange = primaryFooter.Range;
                footerRange.Text = $"Mã đề {ExamCode} - Trang ";

                fields = doc.Fields;

                // 2. Chèn FIELD SỐ TRANG (PAGE)
                insertRange = primaryFooter.Range;          // Lấy toàn bộ Footer
                insertRange.Start = insertRange.End - 1;    // Nhảy đến sát ký tự cuối cùng (Tránh dấu ¶)
                insertRange.Collapse(Word.WdCollapseDirection.wdCollapseStart); // Chốt tọa độ
                pageField = fields.Add(insertRange, Word.WdFieldType.wdFieldPage, ref missing, true);

                // 3. Chèn DẤU GẠCH CHÉO " / "
                if (insertRange != null) Marshal.ReleaseComObject(insertRange); // Dọn rác biến cũ
                insertRange = primaryFooter.Range; // Lấy lại Footer MỚI (lúc này đã dài ra)
                insertRange.Start = insertRange.End - 1;
                insertRange.Collapse(Word.WdCollapseDirection.wdCollapseStart);
                insertRange.Text = " / ";

                // 4. Chèn FIELD TỔNG SỐ TRANG (NUMPAGES)
                if (insertRange != null) Marshal.ReleaseComObject(insertRange);
                insertRange = primaryFooter.Range;
                insertRange.Start = insertRange.End - 1;
                insertRange.Collapse(Word.WdCollapseDirection.wdCollapseStart);
                //numPagesField = fields.Add(insertRange, Word.WdFieldType.wdFieldNumPages, ref missing, true);
                insertRange.Text = doc.ComputeStatistics(Word.WdStatistic.wdStatisticPages).ToString();

                // 5. Căn phải cho toàn bộ Footer
                if (footerRange != null) Marshal.ReleaseComObject(footerRange);
                footerRange = primaryFooter.Range; // Gọi lại Range để set ParagraphFormat an toàn
                paragraphFormat = footerRange.ParagraphFormat;
                paragraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphRight;
            }
            catch (System.Exception ex)
            {
                throw ex;
            }
            finally
            {
                // GIẢI PHÓNG TOÀN BỘ RÁC RCW
                if (paragraphFormat != null) Marshal.ReleaseComObject(paragraphFormat);
                if (insertRange != null) Marshal.ReleaseComObject(insertRange);
                if (numPagesField != null) Marshal.ReleaseComObject(numPagesField);
                if (pageField != null) Marshal.ReleaseComObject(pageField);
                if (fields != null) Marshal.ReleaseComObject(fields);
                if (footerRange != null) Marshal.ReleaseComObject(footerRange);
                if (primaryFooter != null) Marshal.ReleaseComObject(primaryFooter);
                if (footers != null) Marshal.ReleaseComObject(footers);
                if (firstSection != null) Marshal.ReleaseComObject(firstSection);
                if (sections != null) Marshal.ReleaseComObject(sections);
            }
        }

        #endregion

        #region XỬ LÝ PHẦN DẪN
        public void formatPage(Document Doc)
        {
            Range content = Doc.Content; Word.Font DocFont = content.Font; Paragraphs DocPars = Doc.Paragraphs; ParagraphFormat pFormat = DocPars.Format;

            DocFont.Size = 12;              //Doc.Content.Font.Name = "Times New Roman";
            DocPars.LeftIndent = 0; DocPars.RightIndent = 0; DocPars.FirstLineIndent = 0;
            
            pFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceMultiple;
            pFormat.LineSpacing = 13.45f; //12 -> Single ; 13.45 -> 1.12
            pFormat.SpaceBefore = 3;
            pFormat.SpaceAfter = 0;
            
            Word.Find findObj = content.Find;   // 2. Tách Find và Replacement ra biến riêng
            Word.Replacement replaceObj = findObj.Replacement;           
            findObj.ClearFormatting();           // Dùng các biến đã tách để thao tác
            replaceObj.ClearFormatting();

            findObj.Execute(FindText: "^13[ ^13]{1,}", MatchWildcards: true, ReplaceWith: "^p", Replace: Word.WdReplace.wdReplaceAll);
            findObj.Execute(FindText: "[ ]{2,}", MatchWildcards: true, ReplaceWith: " ", Replace: Word.WdReplace.wdReplaceAll);
            //findObj.Execute(FindText: ":[ ]{1,}:", MatchWildcards: true, ReplaceWith: ":", Replace: Word.WdReplace.wdReplaceAll);

            if (replaceObj != null) Marshal.ReleaseComObject(replaceObj);
            if (findObj != null) Marshal.ReleaseComObject(findObj);
            Marshal.ReleaseComObject(pFormat); Marshal.ReleaseComObject(DocPars); Marshal.ReleaseComObject(DocFont); Marshal.ReleaseComObject(content);
        }
        public void InsertPartsHeader(Range rgn, int index, int type, int num)
        {
            //Chèn S1 và S2
            rgn.Collapse(WdCollapseDirection.wdCollapseEnd);
            rgn.InsertAfter(S1[index] + S2[type]);
            Word.Font rgnFont = rgn.Font;
            rgnFont.Bold = 1;
            rgnFont.Color = WdColor.wdColorAutomatic;
            
            string S3;  // 3. Chuẩn bị chuỗi S3 (Chỉ tạo đúng 1 chuỗi cần thiết dựa vào type) để tăng hiệu suất
            switch (type)
            {
                case 0:
                    S3 = $"Thí sinh trả lời từ câu 1 đến câu {num}. Mỗi câu hỏi thí sinh chỉ chọn một phương án.\r"; break;
                case 1:
                    S3 = $"Thí sinh trả lời từ câu 1 đến câu {num}. Trong mỗi ý a), b), c), d) ở mỗi câu, thí sinh chọn đúng hoặc sai.\r"; break;
                case 2:
                    S3 = $"Thí sinh trả lời từ câu 1 đến câu {num}.\r";break;
                case 3:
                    S3 = $"Thí sinh trình bày lời giải từ câu 1 đến câu {num}.\r";break;
                default:
                    S3 = "\r"; break; // Lưới an toàn nếu type nằm ngoài 0-3                    
            }
            ;
            rgn.Collapse(WdCollapseDirection.wdCollapseEnd);            
            rgn.InsertAfter(S3);                       
            rgnFont.Bold = 0;
            if (rgnFont != null) Marshal.ReleaseComObject(rgnFont);
            //Không release(rgn) ở đây, mà release nó trong phần chính
        }
        public void deleteNguon(Range[] parts)
        {            
            if (parts[0] == null) return;
            Range rgn = parts[0].Duplicate;    
            rgn.Collapse(WdCollapseDirection.wdCollapseEnd);
            rgn.MoveEnd(WdUnits.wdParagraph, 1); rgn.Start++;   //Lấy ra sau ID 1 kí tự để bỏ qua luôn kí hiệu ] của ID           
            var regex = Regex.Match(rgn.Text, @"^\s*[\(\[]([^\]\)]*)");
            if (regex.Success)
            {                
                rgn.End = rgn.Start + regex.Length + 1;                 //Lấy về sau thêm 1 kí tự (là ) hoặc ] ) nên phải cộng thêm 1
                rgn.Text = "";
            } 
            if (rgn!=null) Marshal.ReleaseComObject(rgn);
        }        
        public void createAnserTables(Range rgn, string answer, int type)
        {                       
            string[] data = answer.Split('*');
            if (data.Length==0) return;

            int maxcol = (type == 0 ? 21 : 11);     //Với câu trắc nghiệm, số cột ghi đáp án max = 20 ;  với các câu còn lại, số cột max = 10
            int ncol = Math.Min(maxcol, data.Length); int nrow = 2* (data.Length / maxcol + 1);     //Nhân 2 số dòng, nếu <=20 câu: 2 dòng, (20;40] câu-> 4 dòng...
            
            Document Doc = rgn.Document;
            Tables tables = Doc.Tables;
            Table tbl = tables.Add(rgn, nrow, ncol);
            
            for (int i = 1; i <= nrow; i+=2)        
            {
                Cell currentCell = tbl.Cell(i,1); Range cellRange = currentCell.Range;
                cellRange.Text = "Câu"; 
                Marshal.ReleaseComObject(cellRange); Marshal.ReleaseComObject(currentCell);
                
                currentCell = tbl.Cell(i + 1, 1); cellRange = currentCell.Range;
                cellRange.Text = "Chọn";
                Marshal.ReleaseComObject(cellRange); Marshal.ReleaseComObject(currentCell);

            }
            ncol--;
            for (int j = 0; j < data.Length - 1; j++)
            {
                Cell currentCell = tbl.Cell(2 * (j / ncol) + 1, j % ncol + 2); Range cellRange = currentCell.Range;
                cellRange.Text = (j + 1).ToString();
                Marshal.ReleaseComObject(cellRange); Marshal.ReleaseComObject(currentCell);

                currentCell = tbl.Cell(2 * (j / ncol) + 2, j % ncol + 2); cellRange = currentCell.Range;
                cellRange.Text = data[j].ToString();
                Marshal.ReleaseComObject(cellRange); Marshal.ReleaseComObject(currentCell);
            }
            Borders tableBorder = tbl.Borders;
            tableBorder.Enable = 1; // Kẻ khung
            Marshal.ReleaseComObject(tableBorder);

            tbl.AutoFitBehavior(Word.WdAutoFitBehavior.wdAutoFitContent);           // Căn bảng vừa nội dung bên trong                       

            /*tbl.Columns[1].PreferredWidthType = Word.WdPreferredWidthType.wdPreferredWidthPoints;   //Ép cứng Cột 1 thành 5cm
            tbl.Columns[1].PreferredWidth = Doc.Application.CentimetersToPoints(5);*/

            Range tableRange = tbl.Range;
            ParagraphFormat parFmt = tableRange.ParagraphFormat;
            Cells tableCells = tableRange.Cells;
            parFmt.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;    // Căn giữa nội dung trong ô cho đẹp
            tableCells.VerticalAlignment = Word.WdCellVerticalAlignment.wdCellAlignVerticalCenter;
            
            if (tableCells!=null) Marshal.ReleaseComObject(tableCells);
            if (parFmt!=null) Marshal.ReleaseComObject(parFmt);
            if (tableRange!=null) Marshal.ReleaseComObject(tableRange);

            if (tbl!=null) Marshal.ReleaseComObject(tbl);
            if (tables!=null) Marshal.ReleaseComObject(tables);
            if (Doc!=null) Marshal.ReleaseComObject(Doc);

            // Lưu ý: Nếu muốn chắc ăn hơn (tránh Word tự resize lại khi in), tắt chế độ AutoFit của bảng đi sau khi đã setup xong: tbl.AllowAutoFit = false;
            
        
        }

        #endregion KẾT THÚC XỬ LÝ PHẦN DẪN
        #region XỬ LÝ SUBID
        public Range[] setpartsOnproblem(Range rgn, int type, int lengthID)     //Tạo các phần nhận dạng + lấy đáp án trong 1 câu
        {
            Range[] result = new Range[10];             //[0]: ID; [1]-[6]: SubID; [7]:dapan ; [8]:loigiai; [9]: toàn bộ range. Cho phép scale lên đến 6 phương án trong câu TN. Sửa đổi option này trong Resources.n_SubID*/
            Document Doc = rgn.Document;
                       
            #region LÀM SẠCH CÁC YẾU TỐ TRONG CÂU TRẮC NGHIỆM

            Doc.ConvertNumbersToText();
            
            //BƯỚC 1: Giết mọi hyperlink, nếu 1 parts bị dinh hyperlink, Text của nó sẽ cho kết quả là null            
            while (rgn.Hyperlinks.Count > 0)            
                rgn.Hyperlinks[1].Delete();
            rgn.Borders.Enable = 0;         //Xóa mọi khung viền (nếu có)

            // BƯỚC 3: XÓA CONTENT CONTROL
            ContentControls ccs = rgn.ContentControls;
            foreach (ContentControl cc in ccs)
            {
                cc.LockContentControl = false;
                cc.LockContents = false;
                cc.Delete(false);
                Marshal.ReleaseComObject(cc);
            }
            if (ccs != null) Marshal.ReleaseComObject(ccs);

            //BƯỚC 2: Phân tách các vùng nhận dạng
            int subID_start = -1, answers_start = rgn.End, solving_start = rgn.End; // Khởi tạo cờ hiệu an toàn                        
            Regex regexPattern = new Regex(@"^(?:(?<options>[ \t]*[A-D\u0391\u0410\uFF21\u0392\u0412\uFF22\u0421\uFF23\uFF24][.\)])|(?<answer>[ \t]*(ĐÁP\s*ÁN|ĐÁP\s*SỐ)(?:\s*:|\s*[\r\n\v]+|\s*$))|(?<solving>[ \t]*(LỜI\s*GIẢI|GIẢI|HƯỚNG\s*DẪN)(?:\s*:|\s*[\r\n\v]+|\s*$))|(?<het>\-*\s*HẾT\s*\-*))", RegexOptions.IgnoreCase | RegexOptions.Compiled);
            Word.Paragraphs paras = rgn.Paragraphs;
            for (int i = 1; i <= paras.Count; i++)
            {
                Word.Paragraph currentPar = null;
                Word.Range parRange = null;
                try
                {
                    currentPar = paras[i]; parRange = currentPar.Range; string parText = parRange.Text;
                    if (parText.Length < 3) continue;       // Yên tâm dùng continue, finally sẽ dọn rác
                    Match match = regexPattern.Match(parText);
                    if (match.Success)
                    {
                        int res = parRange.Start;                        
                        if (match.Groups["options"].Success && subID_start == -1)   // Chỉ lấy tọa độ của đáp án ĐẦU TIÊN                        
                            subID_start = res;
                        if (match.Groups["answer"].Success && type < 3)             // Không lấy chuỗi đáp án với câu tự luận
                        {
                            answers_start = res;
                            result[7] = Doc.Range(answers_start, answers_start + match.Length);
                        }
                        if (match.Groups["solving"].Success)                        // Lấy chuỗi lời giải với mọi loại câu
                        {
                            solving_start = res;
                            result[8] = Doc.Range(solving_start, solving_start + match.Length);
                        }
                        if (match.Groups["het"].Success) break;                     // Yên tâm dùng break, finally sẽ dọn rác
                    }
                }
                finally
                {
                    // TẤT CẢ rác COM sinh ra trong vòng lặp này sẽ BỊ TIÊU DIỆT tại đây
                    if (parRange != null) Marshal.ReleaseComObject(parRange);
                    if (currentPar != null) Marshal.ReleaseComObject(currentPar);
                }
            }            
            if (paras != null) Marshal.ReleaseComObject(paras); // Dọn dẹp collection gốc chứa tất cả Paragraphs

            

            //BƯỚC 4: HỦY BẢNG CHO CÂU TRẮC NGHIỆM: Xoá tất cả bảng trong subID. Việc này cần làm trước khi setparts vì nếu không, thao tác hủy bảng sẽ khiến các Range chạy lung tung
            Range subID = null;
            if (type < 2 && subID_start != -1 && subID_start <= Math.Min(answers_start, solving_start))
            {
                subID = Doc.Range(subID_start, Math.Min(Doc.Content.End, Math.Min(answers_start, solving_start)));
                Word.Tables tables = subID.Tables;
                if (tables.Count > 0)
                {
                    // Phải lặp ngược từ dưới lên để tránh lỗi Range bị lệch khi hủy bảng
                    for (int i = tables.Count; i >= 1; i--)
                    {
                        Table table = tables[i];
                        Range newPar = table.ConvertToText(Word.WdTableFieldSeparator.wdSeparateByParagraphs);
                        if (newPar != null) Marshal.ReleaseComObject(newPar);
                        if (table != null) Marshal.ReleaseComObject(table);
                    }
                }
                if (tables != null) Marshal.ReleaseComObject(tables);
                
            }
            
            #endregion LÀM SẠCH

            // BƯỚC 5: CẮT PARTS 
            result[0] = Doc.Range(rgn.Start, rgn.Start + lengthID); //Nếu đặt 2 lệnh này lên đầu, khi có thao tác hủy bảng sẽ khiến 2 ô này biến mất!!!            
            result[9] = rgn.Duplicate;                              //Duplicate để tách biệt với rgn của hàm cha!
            if (subID!=null) getOptionsRange(subID, result);        //Lấy parts[1]-parts[4]
            if (subID != null) Marshal.ReleaseComObject(subID);

            // BƯỚC 6: KÉO DÀI ĐÁP ÁN, LỜI GIẢI
            if (result[7] != null)
            {
                if (result[8] != null && result[8].Start > result[7].Start) result[7].End = result[8].Start - 1;
                else result[7].End = result[9].End - 1;
            }
            if (result[8] != null && result[9] != null) result[8].End = result[9].End - 1;
            solving.Add(result[8] != null ? result[8].Duplicate : null);

            if (Doc != null) Marshal.ReleaseComObject(Doc);
            return result;
        }
        public void getOptionsRange(Range rgn, Range[] result)
        {
            string text = rgn.Text;
            if (string.IsNullOrEmpty(text)) return;

            // 1. RADAR: Quét lấy danh sách đáp án hợp lệ bằng Regex. Các kí tự Unicode kì lạ kia là giả A, giả B, giả C, giả D. Dùng Alt-X trên Word sẽ thấy chúng
            // =========================================================================================
            // 1. RADAR (C# Regex): Quét màng lọc đầu tiên trên chuỗi thuần túy (String)
            // Điều kiện Lookbehind: (1) Đầu chuỗi | (2) 1 Tab | (3) >= 2 khoảng trắng | (4) Enter/Tab + 1 khoảng trắng | (5) 1 Enter
            // =========================================================================================
            Regex regex = new Regex(@"(?<=^|^[ ]|\t|[ ]{2,}|[\r\n\v\t][ ]|[\r\n\v])[A-D\u0391\u0410\uFF21\u0392\u0412\uFF22\u0421\uFF23\uFF24][.)]",RegexOptions.IgnoreCase | RegexOptions.Compiled);
            MatchCollection matches = regex.Matches(text);
            if (matches.Count == 0) return;         // Không thấy gì ở RADAR thì thoát luôn cho nhẹ máy
            Word.Range searchRange = rgn.Duplicate; // 2. MISSILE: Dải Range dùng để dò tìm thực tế trên Word
            int globalstart = rgn.Start;
            int idx = 1;                            //Mảng lưu các phương án A. B. C. D. bắt đầu từ 1
            foreach (Match match in matches)
            {
                string option = match.Value;        
                Word.Find currentFind = searchRange.Find; currentFind.ClearFormatting(); currentFind.Wrap = Word.WdFindWrap.wdFindStop;

                // PHẢI LÀ WHILE: Nếu trúng hàng giả, tiếp tục dò tìm phía trước!
                while (currentFind.Execute(FindText: option, MatchWildcards: false, Forward: true))
                {
                    Word.Range checkRange = searchRange.Duplicate;
                    checkRange.Collapse(Word.WdCollapseDirection.wdCollapseStart);
                    int moved = checkRange.MoveStartWhile(" \t\r\n\v", Word.WdConstants.wdBackward);
                    bool OK = false;

                    switch (moved)
                    {
                        case 0:  OK = (checkRange.Start == globalstart); break;  // Tương ứng Điều kiện (1): Không có khoảng trắng nào. Hợp lệ CHỈ KHI "A." đang ghim sát vào vách tường của rgn.                                                                                 
                        case -1: OK = (checkRange.Text != " ") ? true : (checkRange.Start == globalstart); break;
                        // Tương ứng Điều kiện (2) và (5): Có đúng 1 khoảng trắng/tab/enter. Nếu là \t, \r, \n, \v -> HOÀN TOÀN HỢP LỆ.
                        // Nếu là " " (1 dấu cách đơn độc) -> BỊ LOẠI (vì vi phạm ĐK 3 là phải có >= 2 dấu cách). NGOẠI LỆ: 1 dấu cách này lại nằm ngay đầu file/range.
                        default: if (moved <= -2) OK = true; break;
                        // Tương ứng Điều kiện (3) và (4): Lùi được từ 2 ký tự trở lên (moved <= -2) (Ví dụ: 2 dấu cách, 1 tab + 1 cách, 1 enter + 1 cách...)
                        // Khi Word lùi >= 2 ký tự trắng bất kỳ, nó đủ an toàn để khẳng định đây là một khối độc lập.
                    }
                    if (checkRange != null) Marshal.ReleaseComObject(checkRange);
                    if (OK)     // TÌM THẤY HÀNG THẬT
                    {                       
                        result[idx++] = searchRange.Duplicate;                        
                        searchRange.Collapse(Word.WdCollapseDirection.wdCollapseEnd);   // Thu hẹp searchRange để quét tiếp đáp án 
                        searchRange.End = rgn.End;
                        break; // Thoát vòng lặp while, chuyển sang Match (đáp án) tiếp theo
                    }
                    else
                    {
                        // TÌM TRÚNG HÀNG GIẢ (ví dụ: chữ c. trong từ góc.). Ép searchRange vượt qua ranh giới của chữ giả này để tiếp tục quét tìm C. ở đoạn sau                        
                        searchRange.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                        searchRange.End = rgn.End;
                        // Vòng lặp while sẽ tự động quay lại và Execute tìm tiếp!
                    }
                }
                if (currentFind != null) Marshal.ReleaseComObject(currentFind);
                if (idx == 7) break; // Chỉ lấy tối đa 6 đáp án
            }
            if (searchRange != null) Marshal.ReleaseComObject(searchRange);
        }
                    
                    
                
        public void formatProblem(Range[] parts, int type)
        {                     
            //Tô màu xanh cho ID            
            if (parts[0] != null) 
            {
                Word.Font partFont = parts[0].Font;
                partFont.Bold = 1; partFont.Color = WdColor.wdColorBlue;
                if (partFont!=null) Marshal.ReleaseComObject(partFont);            
            }

            //Tô màu xanh nhạt cho SubID. Các subID được đánh thứ tự a), b) ,c), d) cho câu Đ-S và A., B. , C. , D. cho câu TN
            string S = " abcd";
            for (int i = 1; i <= int.Parse(Resources.n_SubID); i++)            
                if (parts[i] != null)
                {
                    Word.Font partFont = parts[i].Font;
                    partFont.Bold = 1; partFont.Color = WdColor.wdColorLightBlue;
                    parts[i].Text = (type == 0 )? $"{char.ToUpper(S[i])}." : $"{S[i]})";    //Đây là cú pháp String Interpolation ($) (nội suy chuỗi)
                    if (partFont != null) Marshal.ReleaseComObject(partFont);
                }            
            }
        public void set_answer(Range[] parts, int type)     //Lấy đáp án trên các subID để ghi vào 3 string answerTable tương ứng với 3 dạng câu
        {
            if (type < 2)
            {
                string dapan = ""; string T1 = "$ABCD";
                for (int i = 1; i <= int.Parse(Resources.n_SubID); i++)
                {
                    if (type == 0 && parts[i] != null && underline(parts[i])) dapan += T1[i];
                    if (type == 1 && parts[i] != null) dapan += underline(parts[i]) ? "Đ" : "S";
                    if (parts[i] != null && underline(parts[i])) parts[i].Underline = 0;
                }
                answerTable[type] += dapan + "*";
            }
            //Lấy chuỗi đáp án phía sau dòng "Đáp án:" của câu TLN, parts[7]: đáp án, parts[8]: lời giải, parts[9]: range của toàn bộ câu hỏi
            if (type == 2 && parts[7] != null)
            {
                string stringDA = parts[7].Text;
                stringDA = stringDA.Substring(stringDA.IndexOf(':'));
                answerTable[type] += Regex.Replace(stringDA, @"[^0-9.,-]", "")  + "*";              //Xoá tất cả các kí tự lạ, chỉ giữ lại số và dấu                 
            }
        }
        
        /*public List<Range> getRangeOfSubID (Range rgn)  //Lấy Range của vùng chứa các SubID
        {            
            
            List<Range> result = new List<Range>();
            Range x = rgn.Duplicate; // x: Range lưu vị trí cuối problem
            //Lấy tất cả các SubID, nếu có đáp án hoặc lời giải thì đẩy x.End lên Start của các CC này. Chú ý là tất cả các Range này
            //sau đó phải -1 để tránh bị giẫm lên các CC phía sau
            foreach (ContentControl cc in rgn.ContentControls)
            {
                if (cc != null && cc.Title.StartsWith("SubID")) result.Add(cc.Range);
                if (cc != null && cc.Title == "dapan")   x.End = Math.Min(x.End, cc.Range.Start);
                if (cc != null && cc.Title == "loigiai") x.End = Math.Min(x.End, cc.Range.Start);
            }
            x.Collapse(WdCollapseDirection.wdCollapseEnd); x.Start--;
            result.Add(x);
            for (int i = 0; i < result.Count - 1; i++)
            {                
                result[i].End = result[i + 1].Start - 1;
            }
            result.RemoveAt(result.Count - 1);
            return result;
        }*/
        public void cleanUp(Range rgn,string[] deleteString)
        {
            Word.Find findObj = rgn.Find;           // Tách Find và Replacement ra biến riêng
            Word.Replacement replaceObj = findObj.Replacement;
            findObj.ClearFormatting();              // Dùng các biến đã tách để thao tác
            replaceObj.ClearFormatting();
            
            for(int i=0;i<deleteString.Length;i++)
                findObj.Execute(FindText: deleteString[i], ReplaceWith: "", Replace: Word.WdReplace.wdReplaceAll, Forward: true, Wrap: Word.WdFindWrap.wdFindStop, MatchWildcards:false);

            Paragraphs pars = rgn.Paragraphs; TabStops tabStops = pars.TabStops;
            tabStops.ClearAll();
            
            if (tabStops != null) Marshal.ReleaseComObject(tabStops);
            if (pars!=null) Marshal.ReleaseComObject(pars);
            if (replaceObj != null) Marshal.ReleaseComObject(replaceObj);
            if (findObj != null) Marshal.ReleaseComObject(findObj);
            // Chú ý tham số: wdFindStop. Nó bảo Word: "Chỉ tìm trong Range này thôi, hết Range thì dừng lại, nếu để wdFindContinue, nó sẽ đi kiếm TOÀN BỘ văn bản.
        }
        public float maxLength(Range rgn)
        {
            float result = 0;
            Range tmp = null;
            foreach (Paragraph par in rgn.Paragraphs)
            {                
                if (par.Range.ComputeStatistics(Word.WdStatistic.wdStatisticLines) > 1) return (float)int.MaxValue;
                tmp = par.Range.Duplicate;
                tmp.Collapse(WdCollapseDirection.wdCollapseEnd);
                tmp.MoveStart(WdUnits.wdCharacter, -1);
                float r = tmp.Information[WdInformation.wdHorizontalPositionRelativeToTextBoundary];
                result = Math.Max(result, r);                
            }
            if (tmp!=null) Marshal.ReleaseComObject(tmp);
            return result;
        }
        public void shuffle_subID(Range subID, Range[] parts)
        {
            Document Doc = parts[9].Document;                       
            (int, int)[] level = new (int, int)[subID.Paragraphs.Count + 1];      //Thêm 1 phần tử để bỏ qua phần tử 0 cho khớp với stt các subID
            Range tmp = null, rgn = null, lowerRange = null;
            Paragraphs upperPars = null, lowerPars = null;
           
            Word.Paragraph pTemp = null;    // Biến tạm để hứng Paragraph trung gian (QUAN TRỌNG)
            Word.Paragraph pSource = null;  // Dùng cho vòng lặp cuối
            int CountPars = 0;
            try
            {
                //Lấy chuỗi ghi level ngay sau subID của câu Đ-S, nếu không tìm thấy thì level của subID đó là 0
                upperPars = subID.Paragraphs; CountPars = upperPars.Count;
                for (int i = 1; i <= CountPars; i++)
                {                    
                    level[i] = (i, 0);
                    pTemp = upperPars[i];   /// !!! BẮT LẤY PARAGRAPH TRƯỚC. NẾU VIẾT tmp = upperPars[i].Range SẼ SINH RÁC DO upperPars[i] KHÔNG ĐƯỢC GÁN VÀO ĐÂU CẢ
                    tmp = pTemp.Range;      /// Rồi mới lấy Range của paragraph chứa subID
                    string text = tmp.Text;
                    var regex = Regex.Match(text, @"^[ABCD][\.\)](\s{0,2}\[(\d)\])", RegexOptions.IgnoreCase);   //Mỗi subID luôn đảm bảo kí tự bắt đầu phải là A,B,C,D chắc chắn là không có khoảng trắng-> Xem lại mục setparts
                    if (regex.Success)
                    {
                        level[i].Item2 = int.Parse(regex.Groups[2].Value);                                                
                        tmp.Start += regex.Groups[1].Index; tmp.End = tmp.Start + regex.Groups[1].Length;
                        tmp.Delete(); //Xóa luôn chuỗi ghi level ngay sau subID                        
                    }
                    Marshal.ReleaseComObject(tmp); tmp = null;
                    Marshal.ReleaseComObject(pTemp); pTemp = null;

                }
                if (!shuffle_sub) return;
                Shuffle(level, 1, level.Length - 1);   //Xáo trộn ngẫu nhiên các phần tử trong mảng level, sau đó xếp lại theo thứ tự độ khó (Item2) tăng dần. Void Shuffle nằm dưới cùng của code
                Array.Sort(level, 1, level.Length - 1, Comparer<(int, int)>.Create((x, y) => x.Item2.CompareTo(y.Item2)));

                //Chép nội dung phía sau mỗi subID xuống tuần tự các dòng phía dưới. Biến lowerRange ban đầu giữ lấy vị trí cuối của Doc                
                rgn = Doc.Content; lowerRange = rgn.Duplicate; lowerRange.Collapse(WdCollapseDirection.wdCollapseEnd);                     
                for (int i = 1; i < level.Length; i++)
                {
                    int j = level[i].Item1;                    
                    pTemp = upperPars[j];       /// !!! BẮT LẤY PARAGRAPH TRƯỚC.
                    tmp = pTemp.Range;          /// Rồi mới lấy Range của toàn bộ paragraph chứa subID                    
                    rgn.Collapse(WdCollapseDirection.wdCollapseEnd);    //Nhảy xuống cuối file Doc và chép nội dung của subID xuống                  
                    Word.Range tmpFormat = tmp.FormattedText;           //Khi gọi tmp.FormattedText, nó trả về một đối tượng Range mới mang định dạng của vùng đó
                    rgn.FormattedText = tmpFormat;                      //Ta tạo 1 biến trung gian rồi giải phóng.
                    Marshal.ReleaseComObject(tmpFormat);
                    if (tmp != null)   { Marshal.ReleaseComObject(tmp)  ; tmp = null; }
                    if (pTemp != null) { Marshal.ReleaseComObject(pTemp); pTemp = null; }
                }
                
                //Chép ngược lên lại tuần tự các paragraph (nội dung của các subID)
                lowerRange.End = rgn.End;      // Giãn nội dung lowerRange bao trùm lên nội dung mới chép
                if (rgn != null) { Marshal.ReleaseComObject(rgn); rgn = null; } //QUAN TRỌNG: Giải phóng rgn (đang trỏ vào Doc.Content) trước khi gán mới ---
                lowerPars = lowerRange.Paragraphs;  CountPars = lowerPars.Count;
                for (int i = 1; i <= CountPars; i++)
                {
                    pTemp = upperPars[i];      // Paragraph đích (ở trên)                  
                    tmp = pTemp.Range;         // Lấy Range chứa nội dung paragraph thứ i ở trên (chứa subID)
                    
                    pSource = lowerPars[i];    // Paragraph nguồn (ở dưới)
                    rgn = pSource.Range;       // rgn: source. Lấy nội dung paragraph thứ i ở dưới                    

                    tmp.MoveEnd(Word.WdUnits.wdCharacter, -1);      //if (tmp.Text.EndsWith("\r")): Thừa cái này->Chậm
                    rgn.MoveEnd(Word.WdUnits.wdCharacter, -1);      //if (rgn.Text.EndsWith("\r")) 

                    Word.Range rgnFmt = rgn.FormattedText;          // Xử lý COM ngầm của FormattedText
                    tmp.FormattedText = rgnFmt;
                    if (rgnFmt != null) { Marshal.ReleaseComObject(rgnFmt); rgnFmt = null; }
                    if (tmp != null) { Marshal.ReleaseComObject(tmp); tmp = null; }
                    if (rgn != null) { Marshal.ReleaseComObject(rgn); rgn = null; }
                    if (pTemp != null)   { Marshal.ReleaseComObject(pTemp); pTemp = null; }
                    if (pSource != null) { Marshal.ReleaseComObject(pSource); pSource = null; }
                }            
                //Việc chép các Paragraph nguồn (ở dưới) lên trên sẽ làm parts[1]-parts[4] bị Collapse về Start, ta cần giãn ra 2 kí tự
                for (int i = 1; i <= int.Parse(Resources.n_SubID); i++)
                    if (parts[i]!=null) 
                        parts[i].End = parts[i].Start + 2;
                lowerRange.Delete();                
            }
            catch { throw; }
            finally
            {
                // Dọn dẹp lưới an toàn (cho các biến outer)
                if (tmp != null) Marshal.ReleaseComObject(tmp);
                if (rgn != null) Marshal.ReleaseComObject(rgn);
                if (pTemp != null) Marshal.ReleaseComObject(pTemp);     // Thêm cái này
                if (pSource != null) Marshal.ReleaseComObject(pSource); // Thêm cái này
                if (lowerRange != null) Marshal.ReleaseComObject(lowerRange);
                if (upperPars != null) Marshal.ReleaseComObject(upperPars);
                if (lowerPars != null) Marshal.ReleaseComObject(lowerPars);
                if (Doc != null) Marshal.ReleaseComObject(Doc);                
            }                                    
        }

        public void format_ID(Range[] parts, int type)
        {
           //Lấy Range chứa tất cả các phương án trắc nghiệm. Nếu không có phương án nào thì return; Ngược lại thì kéo dài Range của SubID
            if (parts[0] == null || (type<2 && parts[1]==null)) return;
            Document Doc = parts[0].Document;
            Range subID = null;
            
            if (type < 2)
            {
                subID = Doc.Range(parts[1].Start, parts[9].End);
                if (parts[8] != null) subID.End = Math.Min(subID.End, parts[8].Start);
                if (parts[7] != null) subID.End = Math.Min(subID.End, parts[7].Start);

                subID.MoveStartUntil("\r", -10);     //Di chuyển Start đến chỗ xuống dòng (kết thúc phần dẫn) để tẩy các kí tự đặc biệt trước phương án A.
                if (subID == null) return;

                //Làm sạch văn bản- CỰC KÌ QUAN TRỌNG-> Đảm bảo rằng trên mỗi SubID không có kí tự đặc biệt.
                string[] deleteString = { "^t", "^l", "^m", "^p", "  " };   //^m: Xuống dòng thủ công, ^s: non-breaking space (kí hiệu giống chữ độ), ^l:kí hiệu ngắt dòng
                cleanUp(subID, deleteString);

                for (int i = 2; i <= int.Parse(Resources.n_SubID); i++)        //Trước phương án 1 đã có "\n" nên ta chỉ cần thêm "\n" từ phương án 2 trở đi
                    if (parts[i] != null)
                    {
                        parts[i].InsertParagraphBefore();       //Không dùng nên insertbefore("\n") - Nên hỏi AI cái này
                        parts[i].Start++;
                    }
                subID.InsertParagraphAfter();
                if (parts[7] != null) parts[7].Start = subID.End;
                else
                    if (parts[8] != null) parts[8].Start = subID.End;

                //Thêm xuống dòng vào sau Range subID. Vì ngay sau subID là parts[7] hoặc parts[8] nên có thể xảy ra sự chồng lấn, ta đẩy cần Start của parts phía sau xuống 1 đơn vị
                //Đến đây, mỗi phương án trắc nghiệm đều chiếm đúng 1 paragraph. Ta có thể xáo các SubID và tính được chiều dài lớn nhất của các SubID
                shuffle_subID(subID, parts);    //Xáo p.án trắc nghiệm, nếu shuffle_sub = false thì chỉ tẩy các level trong subID thôi
            }
            
            formatProblem(parts, type);     //Tô màu câu và các phương án trắc nghiệm, sử dụng cho mọi loại câu
            if (choice > 0) set_answer(parts, type);        //Lấy đáp án ghi vào answerTable, sử dụng cho type <=2

            if (type < 2)
            {
                Word.PageSetup setup = Doc.PageSetup;
                float pagewidth = (setup.PageWidth - setup.RightMargin - setup.LeftMargin - setup.Gutter);
                Marshal.ReleaseComObject(setup);
                float maxL = maxLength(subID);

                //Nếu chiều dài 1 subID <4.5 chiều dài trang giấy thì ta đặt 4 tabStop, nếu chiều dài subID <2.5 chiều dài trang giấy, ta đặt 2 tabStop
                int CtabStop = (maxL < pagewidth / 4.5 ? 4 : (maxL < pagewidth / 2.5 ? 2 : 1));
                float MyTabStop = 0.5f * (72.0f / 2.54f);   // TabStop 1 = 0.5cm.  Công thức đổi từ cm->point: 72 points per inch / 2.54 cm per inch

                // GẮN TAB STOP 
                Word.ParagraphFormat pFormat = subID.ParagraphFormat;
                Word.TabStops tabStops = pFormat.TabStops;
                tabStops.ClearAll();                        // Nên clear để tránh dính tab cũ từ file gốc
                for (int i = 0; i < CtabStop; i++)
                    subID.Paragraphs.TabStops.Add(MyTabStop + i * pagewidth / CtabStop);

                int step = (CtabStop == 4) ? 1 : 2;         //step: Số bước nhảy qua các SubID, nhảy từ paragraph[cuối - 1] ->[1] mỗi bước nhảy qua [step] paragraph
                if (CtabStop > 1)                           //Chỉ đặt tab nếu CtabStop = 2 hoặc 4
                {
                    Word.Paragraphs paras = subID.Paragraphs;
                    int count = paras.Count;
                    for (int i = count - 1; i >= 1; i -= step)
                    {
                        Paragraph p = paras[i];             //Với mỗi paragraph được xét, cần xoá kí tự xuống dòng ở cuối: Nhảy về kí tự xuống dòng đó, tăng Start lên 1
                        Range pRange = p.Range;             //để ôm trọn kí tự xuống dòng. Chèn vào sau nó 1 kí tự tab-> Đẩy End lên 1 đơn vị để cắt liên hệ với kí tự tab
                        pRange.Collapse(WdCollapseDirection.wdCollapseEnd); 
                        pRange.MoveStart(WdUnits.wdCharacter, -1);
                        pRange.InsertAfter("\t");
                        pRange.MoveEnd(WdUnits.wdCharacter, -1);
                        pRange.Delete();                        //Xoá kí tự xuống dòng. Chú ý lúc này parts[i+1] sẽ bị dính thêm kí tự tab
                        pRange.MoveEnd(WdUnits.wdCharacter, 1); //Bắt lại kí tự tab vừa thêm và xoá gạch chân (nếu có)
                        Word.Font prefixFont = pRange.Font;
                        prefixFont.Underline = WdUnderline.wdUnderlineNone;
                        parts[i+1].MoveStart(WdUnits.wdCharacter, 1);   //Trả lại parts[i+1] như cũ

                        //pRange.Find.Execute(FindText: "^p", ReplaceWith: "\t", Replace: Word.WdReplace.wdReplaceAll, Forward: true, Wrap: Word.WdFindWrap.wdFindStop, MatchWildcards: false);
                        if (prefixFont != null) Marshal.ReleaseComObject(prefixFont);
                        if (pRange != null) Marshal.ReleaseComObject(pRange);
                        if (p != null) Marshal.ReleaseComObject(p);
                    }
                    if (paras != null) Marshal.ReleaseComObject(paras);
                }
                // THÊM TAB PREFIX VÀ TẨY GẠCH CHÂN (Đã fix COM leak)
                Word.Paragraphs paras2 = subID.Paragraphs;
                try
                {
                    int paraCount = paras2.Count;
                    for (int i = 1; i<= paraCount; i++)
                    {
                        Paragraph p = paras2[i];
                        Word.Range pRange = p.Range;
                        Range prefix = pRange.Duplicate;
                        prefix.Collapse(WdCollapseDirection.wdCollapseStart);
                        prefix.Text = "\t";                     //Mỗi paragraph chứa SubID được thêm 1 dấu tab phía trước
                       
                        Word.Font prefixFont = prefix.Font;     //Xử lý dấu gạch chân bị thừa khi chèn phím tab vào trước
                        prefixFont.Underline = WdUnderline.wdUnderlineNone;

                        // Xoá rác ngay trong vòng lặp
                        if (prefixFont != null) Marshal.ReleaseComObject(prefixFont);
                        if (prefix != null) Marshal.ReleaseComObject(prefix);
                        if (pRange != null) Marshal.ReleaseComObject(pRange);
                        if (p != null) Marshal.ReleaseComObject(p);
                    }
                }
                finally
                {
                    if (paras2 != null) Marshal.ReleaseComObject(paras2);
                }
            }
            if (subID  != null) Marshal.ReleaseComObject(subID);
            if (Doc!=null) Marshal.ReleaseComObject(Doc); 
        
        }
        
        #endregion END OF XỬ LÝ SUBID
        #region Dư thừa - Chờ xem xét
        public int getNumtabs(List<Range> tmp, Document tmpDoc)
        {
            /*List<Range> tmp = new List<Range>();            
            foreach (Word.ContentControl cc in rgn.ContentControls)
                if (cc != null && !cc.Title.StartsWith("ID")) tmp.Add(cc.Range);
            for (int i = 0; i < tmp.Count; i++)                                           
                tmp[i].End = (i == tmp.Count - 1) ? rgn.End : tmp[i + 1].Start - 1;*/

            int ncol = int.Parse(Resources.n_SubID);
            int result = 4;
            Word.Table table = tmpDoc.Tables.Add(tmpDoc.Range(0, 0), 1, ncol);
            for (int i = 0; i < tmp.Count; i++)
            {
                table.Cell(1, 1).Range.FormattedText = tmp[i].FormattedText;
                int numberOfLines = table.Cell(1, 1).Range.ComputeStatistics(Word.WdStatistic.wdStatisticLines);
                if (numberOfLines != 0)
                {
                    result = 2;
                    break;
                }
            }
            tmpDoc.Tables[1].Delete();
            table = tmpDoc.Tables.Add(tmpDoc.Range(0, 0), 1, ncol / 2);
            for (int i = 0; i < tmp.Count; i++)
            {
                table.Cell(1, 1).Range.FormattedText = tmp[i].FormattedText;
                int numberOfLines = table.Cell(1, 1).Range.ComputeStatistics(Word.WdStatistic.wdStatisticLines);
                if (numberOfLines == 1) return 2;
            }
            return 1;
            
        }
        public void TrimRangeEnd(Word.Range sourceRange)
        {
            // Danh sách các kí tự muốn loại bỏ:
            char[] charsToTrim = { '\r', '\n', '\t', '\v', '\a', ' ' };
            while (sourceRange.End > sourceRange.Start) // Đảm bảo range không bị rỗng
            {
                string text = sourceRange.Text;  // Kiểm tra an toàn: Nếu text null hoặc rỗng thì dừng
                if (string.IsNullOrEmpty(text)) break;
                char lastChar = text[text.Length - 1];
                if (Array.IndexOf(charsToTrim, lastChar) >= 0)
                {
                    // Nếu có, lùi điểm kết thúc lại 1 đơn vị
                    sourceRange.MoveEnd(Word.WdUnits.wdCharacter, -1);
                }
                else
                {
                    // Nếu gặp kí tự xịn (ví dụ chữ 'A'), dừng vòng lặp ngay
                    break;
                }
            }
        }
        #endregion Dư thừa - Chờ xem xét

        #region XỬ LÝ DỮ LIỆU CHO DATAGRIDVIEW
        public bool underline(Word.Range range)
        {
            // Lấy giá trị underline (ép kiểu về int để dễ so sánh với wdUndefined)
            int underlineValue = (int)range.Underline;
            if (underlineValue == (int)Word.WdConstants.wdUndefined)    // Giá trị 9999999 đại diện cho wdUndefined (trong VSTO/Interop)
                return true;                                            // Một phần có, một phần không
            if (range.Underline == Word.WdUnderline.wdUnderlineNone)
                return false; // Hoàn toàn không gạch chân
            else
                return true; // Toàn bộ range đều được gạch chân            
        }
        public void updateView(FormGenTask form)
        {
            form.dtvProblem.Rows.Clear();
            for (int i = 0; i < form.LstProblem.Count; i++)
            {
                Problem p = new Problem(form.LstProblem[i][0]);
                int type = p.type;
                DataGridViewRow row = new DataGridViewRow();
                row.CreateCells(form.dtvProblem);
                row.SetValues((i + 1).ToString(), false, false, false, false, string.Empty);
                string dapan = ""; string T1 = "$ABCD";
                for (int j = 1; j <= 4; j++)
                {
                    if (type > 1) break;
                    row.Cells[j].Value = form.LstProblem[i][j] != null;
                    if (type == 0 && form.LstProblem[i][j] != null && underline(form.LstProblem[i][j].Range)) dapan += T1[j];
                    if (type == 1 && form.LstProblem[i][j] != null) dapan += underline(form.LstProblem[i][j].Range) ? "Đ" : "S";
                }
                //Lấy chuỗi đáp án phía sau dòng "Đáp án:" (nếu có) trên file Word thay thế cho đáp án ghi nhận từ việc gạch chân
                if (form.LstProblem[i][5] != null)
                {
                    Range rgn = form.LstProblem[i][5].Range; rgn.Collapse(WdCollapseDirection.wdCollapseEnd);
                    rgn.End = (form.LstProblem[i][6] != null ? form.LstProblem[i][6].Range.Start - 1 : form.Doc.Content.End);
                    dapan = rgn.Text;
                }

                row.Cells[5].Value = dapan;
                form.dtvProblem.Rows.Add(row);
                switch (type)
                {
                    case 1: row.DefaultCellStyle.BackColor = Color.LightCyan; break;
                    case 2: row.DefaultCellStyle.BackColor = Color.Ivory; break;
                    case 3: row.DefaultCellStyle.BackColor = Color.LavenderBlush; break;
                }



                /*Range rgn = (i != Cauhoi.Count - 1) ? Doc.Range(Cauhoi[i].Range.End + 1, Cauhoi[i + 1].Range.Start - 1) :
                                                      Doc.Range(Cauhoi[i].Range.End + 1, Doc.Content.End);

                string S = ""; int cntOption = 0;
                foreach (ContentControl cc in rgn.ContentControls)
                {
                    if (!cc.Range.InRange(rgn)) continue;
                    if (cc.Tag.StartsWith("SubID"))
                        S += underline(cc.Range) ? ";\u2714" : ";";
                    else
                        S += ";\u2716";
                    cntOption++;
                    if (cntOption == 4) break;
                }
                string dapan = ""; string T1 = "ABCD";
                string[] tmp = S.Split(';');
                for (int k = 0; k < tmp.Length; k++)
                {
                    if (type == 0 && tmp[k] == "\u2714") dapan += T1[k];
                    if (type == 1)
                    {
                        if (tmp[k] == "\u2714") dapan += "Đ";
                        if (tmp[k] == "") dapan += "S";
                    }
                }
                //Lấy đáp án được ghi sau chuỗi "Đáp án:" trên file Word (nếu có)
                int st = -1, en = rgn.End;
                foreach (ContentControl cc in rgn.ContentControls)
                    if (cc.Tag == "dapan") st = cc.Range.End;
                foreach (ContentControl cc in rgn.ContentControls)
                    if (cc.Tag == "loigiai") en = cc.Range.Start;

                if (st != -1 && type < 2) dapan = Doc.Range(st, en).Text.Trim();
                if (st != -1 && type > 2) dapan = "\u2714";
                //------------------------------------------------
                S = "Câu " + (i + 1).ToString() + S + ";" + dapan;
                tmp = S.Split(';');
                taskForm.dtvProblem.Rows.Add(tmp[0], tmp[1], tmp[2], tmp[3], tmp[4]);*/
            }
        }
        #endregion

        #region THÊM TASKPANE "Generate Task". PHẦN NÀY CÓ 2 VOID: 1) XÓA CÁC TASKPANE HIỆN HỮU 2)THÊM TASKPANE "Generate Task"
        public void cleanUp()
        {
            //Xóa tất cả TaskPane trong ActiveDocument -> Điều này đảm bảo mỗi ActiveDocument chỉ có đúng 1 TaskPane
            for (int i = Globals.ThisAddIn.CustomTaskPanes.Count - 1; i >= 0; i--)
            {
                var pane = Globals.ThisAddIn.CustomTaskPanes[i];
                try
                {
                    // Kiểm tra xem pane này có thuộc Window của Doc đang đóng không. Cần try-catch vì truy cập .Window cũng có thể lỗi nếu nó đã chết)
                    if (pane.Window == Globals.ThisAddIn.Application.ActiveDocument.ActiveWindow)
                        Globals.ThisAddIn.CustomTaskPanes.Remove(pane);
                }
                catch (Exception)   // Nếu lỗi khi check, nghĩa là nó đã chết -> Xóa luôn cho sạch
                {
                    Globals.ThisAddIn.CustomTaskPanes.RemoveAt(i);
                }
            }
        }
        public void createTaskPane(FormGenTask formGenTask)
        {
            //Xóa tất cả TaskPane trong ActiveDocument -> Điều này đảm bảo mỗi ActiveDocument chỉ có đúng 1 TaskPane
            cleanUp();
            var currentTaskPane = Globals.ThisAddIn.CustomTaskPanes.Add(formGenTask, "Generate Task", Globals.ThisAddIn.Application.ActiveDocument.ActiveWindow);
            currentTaskPane.DockPosition = Microsoft.Office.Core.MsoCTPDockPosition.msoCTPDockPositionLeft;
            currentTaskPane.Control.AutoSize = true;
            currentTaskPane.Width = formGenTask.dtvProblem.Width + 50;
            currentTaskPane.Visible = true;
            //currentTaskPane.VisibleChanged += CurrentTaskPane_VisibleChanged;
            //return currentTaskPane;
        }
        #endregion

        #region SETPART + GETPARTS CHO 1 CÂU HỎI. PHẦN NÀY CÓ NHIỆM VỤ THÊM CÁC CONTENTCONTROL LÊN CÁC PHƯƠNG ÁN + ĐÁP ÁN + LỜI GIẢI
        /*public void addCC(Range rgn, string title)
        {
            ContentControl cc = rgn.ParentContentControl;
            if (cc != null)
            {
                if (title == "SubID:" && cc.Title != null && cc.Title.StartsWith("SubID:")) return;
            }
            else
                cc = rgn.ContentControls.Add(WdContentControlType.wdContentControlText, rgn);
            cc.Title = title;
            if (title == "loigiai" || title == "dapan") cc.Appearance = WdContentControlAppearance.wdContentControlHidden;
        }*/




        /*public List<ContentControl[]> getparts(Range story)
        {
            List<Range> tmp = new List<Range>();
            List<ContentControl[]> result = new List<ContentControl[]>();
            foreach (Word.ContentControl cc in story.ContentControls)
                if (cc.Tag != null && cc.Tag.StartsWith("ID")) tmp.Add(cc.Range);
            for (int i = 0; i < tmp.Count; i++)
            {
                //Lấy rgn = Range từ ID đến ID kề sau. Trên rgn này, bỏ các part tương ứng vào các mục 0->6, mục 1->4 dành cho các SubID
                Range rgn = tmp[i];
                rgn.End = (i == tmp.Count - 1) ? story.End : tmp[i + 1].Start - 1;    //Phải lấy trước 1 đơn vị để tránh dẫm lên cái sau
                int idx_SubID = 1; Word.ContentControl[] item = new Word.ContentControl[7];

                foreach (Word.ContentControl cc in rgn.ContentControls)
                {
                    if (cc.Tag != null && cc.Tag.StartsWith("ID")) item[0] = cc;
                    if (cc.Title != null && cc.Title.StartsWith("SubID")) item[Math.Min(4, idx_SubID++)] = cc;
                    if (cc.Title != null && cc.Title == "dapan") item[5] = cc;
                    if (cc.Title != null && cc.Title == "loigiai") item[6] = cc;
                }
                result.Add(item);

                //Trường hợp có nhiều hơn 4 SubID thì các SubID giữa 3 đến 4 sẽ bị xóa hết cho đẹp
                *//*rgn.SetRange(item[3].Range.End + 1, item[4].Range.Start - 1);
                foreach (Word.ContentControl cc in rgn.ContentControls) cc.Delete();*//*
            }
            return result;
        }*/

        #endregion: END SETPART
        
        private void Shuffle<T>(IList<T> source, int L, int R)
        {            
            if (source == null || source.Count <= 1) return;    // Chặn các nguy cơ lỗi biên (Out of Bounds)
            if (L < 0 || R >= source.Count || L >= R) return;
            // Thuật toán Fisher-Yates chuẩn trên đoạn [L, R]: Chạy ngược từ cuối đoạn (R) lùi về đầu đoạn (L)
            for (int i = R; i > L; i--)
            {              
                int k = srand.Next(L, i + 1);   // Chọn ngẫu nhiên vị trí k nằm trong [L;i] (bao gồm cả i)                
                (source[k], source[i]) = (source[i], source[k]);// Cú pháp Swap hiện đại (Tuyệt vời!)
            }        
        }
        public void Dispose()
        {            
            if (original != null)   // 1. Dọn dẹp danh sách original (Truyền từ ngoài vào)
            {
                foreach (var rgn in original)                
                    if (rgn != null) Marshal.ReleaseComObject(rgn);                
                original.Clear();
                original = null;
            }
            
            if (solving != null)    // 2. Dọn dẹp danh sách solving (Sinh ra trong nội bộ)
            {
                foreach (var rgn in solving)                
                    if (rgn != null) Marshal.ReleaseComObject(rgn);                
                solving.Clear();
                solving = null;
            }
            if (outerRange != null) Marshal.ReleaseComObject(outerRange);

            // GC của .NET sẽ tự lo các biến int, string[], Random, lengthID... nên ta không cần lo cho chúng.
        }
    }
}
/*
    XUẤT ĐỀ (format Chuẩn-Choice=0)      XUẤT ĐỀ THEO CÂU (Choice=1)     TRỘN ĐỀ CÓ XÁO SUBID (Choice=3)   TRỘN ĐỀ KO XÁO SUBID (Choice=2)
                    |                                |                               |
<---------------format_ID <------------------------+<------------------------------+
|                   |
Shuffle_subID--Delete nguồn
                    |
               Insert chuỗi HẾT    -----------------> Xong format Chuẩn
                    |
               Tạo đáp án, lgiai   -----------------> Xong Xuất đề theo Câu 

Kỹ thuật Lookbehind: Dùng trong void getOptions()
Câu lệnh Regex (?<=^|\s)[A-D][.)]
1: (?<=^|\s) : Positive Lookbehind: Yêu cầu Regex engine phải kiểm tra xem ngay trước vị trí hiện tại có khớp với điều kiện bên trong
hay không. Tuy nhiên, điều quan trọng nhất là: nó KHÔNG tiêu thụ (consume) các ký tự đó vào kết quả match cuối cùng.
Điều kiện bên trong: Ký tự tiếp theo (A, B, C, D) bắt buộc phải nằm ở đầu dòng, HOẶC đứng ngay sau một khoảng trắng. 
Tại sao nó quan trọng? Nếu không có nó, hệ thống sẽ bắt nhầm chữ "D." trong từ "COVID." hoặc "B." trong "MACB.". 
Nhờ Lookbehind, chữ A, B, C, D phải đứng độc lập. Và vì nó "không tiêu thụ" khoảng trắng, nên tọa độ Match.Index trả về sẽ ghim 
chuẩn xác 100% vào chính chữ cái A, B, C, D chứ không bị lệch mất 1 index do dính khoảng trắng ở trước.

2. [A-D] : Mục tiêu chính Chức năng: Đây là một Character Class (Nhóm ký tự). Nó chỉ định rằng vị trí này bắt buộc phải là một trong
các chữ cái in hoa: A, B, C, hoặc D.(Lưu ý: Vì ở ngoài bạn đã truyền cờ RegexOptions.IgnoreCase, nên thực tế nó sẽ bắt luôn cả a, b,
c, d thường).3. [.)] 
3. Dấu hiệu chốt hạ Ký tự ngay liền sau A, B, C, D bắt buộc phải là một dấu chấm . HOẶC một dấu ngoặc đơn đóng )

💡 Tóm tắt kịch bản hoạt động:Khi Regex quét qua chuỗi: "Tính góc của tam giác ABC. A. 45 độ   B) 60 độ"Gặp chữ "C." (trong ABC.): 
Nó kiểm tra Lookbehind. Trước chữ "C" là chữ "B" (không phải khoảng trắng, cũng không phải đầu dòng) -> Loại!
Gặp chữ "A.": Nó kiểm tra Lookbehind. Trước chữ "A" là một dấu cách (\s) -> Hợp lệ! Theo sau là dấu .-> Match thành công! Trả về kết quả là chuỗi "A.".
Gặp chữ "B)": Trước nó là khoảng trắng, theo sau là dấu ) -> Match thành công! Trả về kết quả là "B)".
Việc hiểu rõ cơ chế Lookbehind này giải thích tại sao trong đoạn code nội suy (context) ở phần trước, chúng ta phải lùi index (MoveStart) một cách thủ công để kiểm tra dấu chấm câu (?, :, .) thay vì nhồi nhét tất cả vào Regex, vì nếu nhồi vào Regex mà không dùng Lookbehind đúng cách, tọa độ Start của Range trong Word sẽ bị lệch hoàn toàn.
 
 */
