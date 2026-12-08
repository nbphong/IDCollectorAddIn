using DocumentFormat.OpenXml.ExtendedProperties;
using IDCollectorAddIn.Properties;
using IDCollectorAddIn.SubFrameworks;
using Microsoft.Office.Interop.Word;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Windows.Forms.VisualStyles;
using System.Xml.Linq;
using static System.Windows.Forms.VisualStyles.VisualStyleElement;
using Word = Microsoft.Office.Interop.Word;

namespace IDCollectorAddIn
{
    internal class FrameworksCommon
    {
        #region: CÁC LỆNH TRUY VẤN INDEX DỮ LIỆU
        public int IndexOf(Range rgn, IList<Problem> data)    //-> Đã xét lỗi memory leak
        {
            //Tìm Index của problem LÀ UPPER vị trí click (rgnOfID < rgn.Start). Việc này được sử dụng trong TH click vào 1 vùng không phải là ID
            if (data.Count == 0) return 0;
            int L = 0, R = data.Count - 1, rgnStart = rgn.Start;    //rgnStart = biến cache để chỉ gọi rgn.Start 1 lần -> tăng tốc chương trình

            if (rgnStart < data[L].rgnOfID.Start) return L;
            if (rgnStart > data[R].rgnOfID.Start) return R + 1;

            while (L < R)
            {
                int mid = L + (R - L) / 2; ; 
                Problem p = data[mid];
                if (rgnStart > p.rgnOfID.Start)
                    L = mid;
                else
                    R = mid;
                if (R - L == 1) break;
            }
            return R;   //Kết quả: rgn nằm trong (L;R)=> Nếu chèn rgn vào Binding thì phải chèn ở vị trí R
        }
        //Tìm Index của problem LÀ UPPER của range (rgnOfID < rgn.Start). Việc này được sử dụng khi click (hoặc chọn) 1 vùng KHÔNG là ID -> Đã xét lỗi memory leak
        /*public int IndexOf(Range rgn, List<Problems> LstProblem)
        {
            if (LstProblem.Count == 0) return 0;
            int L = 0, R = LstProblem.Count - 1;
            if (rgn.Start < LstProblem[L].rgnOfID.Start) return L;
            if (rgn.Start > LstProblem[R].rgnOfID.Start) return R + 1;

            while (L < R)
            {
                int mid = (L + R) / 2; ; Problems p = LstProblem[mid];
                if (rgn.Start > p.rgnOfID.Start) L = mid;
                else R = mid;
                if (R - L == 1) break;
            }
            return R;   //Kết quả: rgn nằm trong (L;R)=> Nếu chèn rgn vào Binding thì phải chèn ở vị trí R
        }*/
        
        /* public int IndexOf(Range rgn, ContentControls allCC)
        {
            //Tìm Index của problem chứa vị trí click (rgnOfID < rgn.Start). Việc này được sử dụng trong TH click vào 1 vùng không phải là ID
            if (allCC.Count == 0) return -1;
            int L = 0, R = allCC.Count - 1;
            
            
            if (rgn.Start < allCC[L].Range.Start) return 0;
            if (rgn.Start > allCC[R].Range.Start) return R + 1;
            while (L < R)
            {
                int mid = (L + R) / 2;
                if (rgn.Start > allCC[mid].Range.Start) L = mid;
                else R = mid;
                if (R - L == 1) break;
            }
            return R;   //Kết quả: rgn nằm trong (L;R)=> Nếu chèn rgn vào Binding thì phải chèn ở vị trí R
        }*/

        public int IndexOf(ContentControl cc, IList<Problem> data)
        {
            //Tìm ĐÚNG Index của problem ID. Việc này được sử dụng trong TH click vào 1 vùng là ID -> Đã xét lỗi memory leak
            if (data.Count == 0) return -1;
            int L = 0, R = data.Count - 1;            
            Range ccRange = null;            
            try
            {
                ccRange = cc.Range;
                (int ccStart, int ccEnd, string ccTag) = (ccRange.Start, ccRange.End, cc.Tag ?? ""); //Cache giá trị của ccRange ra biến để tránh việc gọi nhiều lần làm chậm
                while (L <= R)
                {
                    int mid = L + (R - L) / 2; Problem p = data[mid];
                    if (p.rgnOfID.Start == ccStart && p.rgnOfID.End == ccEnd && ccTag == p.Tag) return mid;
                    if (ccStart > p.rgnOfID.Start) L = mid + 1;
                    else R = mid - 1;
                }
            }
            catch { throw; } // Nếu có lỗi, thì ném lỗi ra ngoài để debug                                
            finally { if (ccRange != null) Marshal.ReleaseComObject(ccRange); }

            return -1;
        }
               
        /*public int IndexOf(ContentControl finditem, List<Problems> LstProblem)
        {
            //Tìm Index của problem chứa đúng ID. Việc này được sử dụng trong TH click vào 1 vùng là ID
            int L = 0, R = LstProblem.Count - 1;
            while (L <= R)
            {
                int mid = (L + R) / 2; Problems p = LstProblem[mid];
                if (p.rgnOfID.Start == finditem.Range.Start && p.rgnOfID.End == finditem.Range.End && finditem.Tag == p.Tag) return mid;
                if (finditem.Range.Start > p.rgnOfID.Start) L = mid + 1;
                else R = mid - 1;
            }
            return -1;
        }*/
        public int IndexOf(Problem p, IList<Problem> data)        //-> Đã xét lỗi memory leak
        {
            Document Doc = null; Range tmp = null; ContentControl parcc = null;
            try
            {
                Doc = p.Doc;                
                tmp = Doc.Range(p.rgnOfID.Start, p.rgnOfID.End);    //p.rgnOfID.Start và p.rgnOfID.End là 2 số nguyên của property rgnOfID chứ không phải đối tượng COM
                if (tmp == null) return -1;
                parcc = tmp.ParentContentControl;
                return IndexOf(tmp.ParentContentControl, data);
            }
            catch { throw; } // Nếu có lỗi, thì ném lỗi ra ngoài để debug                                
            finally 
            {
                if (parcc != null) Marshal.ReleaseComObject(parcc);
                if (tmp != null) Marshal.ReleaseComObject(tmp);                 
            }            
        }

        /*public int IndexOf(Problems p, BindingList<Problems> Binding)
        {
            try
            {
                Range tmp = p.Doc.Range(p.rgnOfID.Start, p.rgnOfID.End);
                return IndexOf(tmp.ParentContentControl, Binding);
            }
            catch
            {
                return -1;
            }
        }*/
        //Tìm Index bên Datagrid chứa đúng ID hiện tại bên file Word 
        public int IndexOf(Problem finditem, DataGridView dtv)         //-> Đã xét lỗi memory leak
        {            
            IList<Problem> data = dtv.DataSource as IList<Problem>;   //Lấy DataSource từ Grid ra và ép kiểu về IList<Problems>. Truyền cái list này vào hàm IndexOf
            if (data != null)                            
                return IndexOf(finditem, data);            
            return -1;
            /*int L = 0, R = dtv.RowCount - 1;
            while (L <= R)
            {
                int mid = (L + R) / 2; Problems p = dtv.Rows[mid].DataBoundItem as Problems; ;
                if (p.rgnOfID.Start == finditem.rgnOfID.Start && p.rgnOfID.End == finditem.rgnOfID.End && p.Tag == finditem.Tag) return mid;
                if (finditem.rgnOfID.Start > p.rgnOfID.Start) L = mid + 1;
                else R = mid - 1;
            }
            return -1;*/
        }
        #endregion: LẤY INDEX

        #region: CÁC LỆNH DÙNG CHUNG CHO INITFORM VÀ FRAMEWORKONFORM
        public Range rgnOfproblem(Problem p, int index, List<Problem> data)
        {
            /* Đưa vào Problem p, output range của toàn bộ p. Do đó, nếu không thành công (end < start) thì phải ReleaseComObject(Doc) do đây là đối tượng thừa trong tình huống này */
            if (p == null) return null;
            if (index < 0) index = IndexOf(p, data);
            if (index != -1)
            {                
                Document Doc = p.Doc;           
                Range contentDoc = null;
                try
                {
                    contentDoc = Doc.Content;
                    int start = p.rgnOfID.Start;    //Chú ý: p.rgnOfID.Start là các số nguyên được lưu trữ lại chứ không phải của đối tượng COM
                    int end = (index != data.Count - 1) ? data[index + 1].rgnOfID.Start : contentDoc.End;
                    if (end < start) return null;

                    Range result = Doc.Range(start, end - 1);
                    if (index != data.Count - 1) return result; //Nếu end >= start và đó không phải là câu cuối trong danh sách thì output rgnOfproblem
                    if (index == data.Count - 1)                //Nếu end >= start và đó là câu cuối trong danh sách thì đi tìm chuỗi "hết"
                    {
                        Word.Paragraphs pars = result.Paragraphs;
                        for (int i = 1; i <= pars.Count; i++)
                        {
                            Range par = pars[i].Range;
                            if (Regex.Match(par.Text, @"^(|\-*)hết(\-*|)[\n\r]$", RegexOptions.IgnoreCase).Success)
                            {
                                result.End = par.Start - 1;
                                if (par != null) Marshal.ReleaseComObject(par);
                                break;
                            }
                            if (par != null) Marshal.ReleaseComObject(par);
                        }
                        if (pars != null) Marshal.ReleaseComObject(pars);
                        return result;
                    }
                }
                catch {}
                finally 
                { 
                    if (contentDoc != null) Marshal.ReleaseComObject(contentDoc);
                    if (Doc != null) Marshal.ReleaseComObject(Doc);
                }                    
            }
            return null;
        }
        public (string nguon, int startIndex, int endIndex) getNguon(Problem p, Range rgn)
        {
            //Input: Problem p và range của toàn bộ câu; Output: Chuỗi nguồn + vị trí bắt đầu + vị trí kết thúc của chuỗi nguồn
            //Dùng để lấy Nguồn đề gán lên comboBox khi enter ID và khi click lên 1 row trên Datagrid
            //Bước 1: Lấy nguồn được ghi trong Tag. Nếu chỉ có nguồn trong Tag thì Item2 = -1, Item3 = -1
            (string, int, int) result = (string.Empty, -1, -1);
            result.Item1 = p?.valueOf("nguon");

            //Bước 2: Lấy nguồn được ghi phía sau ID. Nếu có thì trả về giá trị này + vị trí bắt đầu + vị trí kết thúc của chuỗi nguồn
            rgn.Start = p.rgnOfID.End + 1;
            var regex = Regex.Match(rgn.Text, @"^\s*[\(\[]([^\]\)]*)");
            if (regex.Success) result = (regex.Groups[1].Value.Trim(), rgn.Start, rgn.Start + regex.Length + 1);     //Lấy ra sau thêm 1 kí tự là ) hoặc ]
            return result;
        }
        public Range get_Caudan(Problem p, int index, List<Problem> data)
        {
            Range rgn = rgnOfproblem(p, index, data);
            var x = getNguon(p, rgn);   // Viết tắt cho gọn

            //Nếu p không có Nguồn thì Item3 ==-1. Ngược lại, (Item2,Item3) là Range của Nguồn. Khi đặt rgn.Start = x.endIndex tức là ta nhảy qua chuỗi nguồn
            if (x.endIndex != -1) rgn.Start = x.endIndex;

            //Tìm thấy paragraph bắt đầu bởi 1 phương án trắc nghiệm thì dừng. Nếu không có thì output là range của toàn bộ câu đó
            Word.Paragraphs pars = rgn.Paragraphs; Paragraph par = null; Range parRange = null;
            try
            {
                foreach (Paragraph parLoop in pars)
                {
                    par = parLoop;          // Đặt tên cho parLoop bằng par để xử lý việc dọn dẹp
                    parRange = par.Range;                    
                    if (Regex.IsMatch(parRange.Text, "^([ \t]*)([ABCDabcd][.)])"))
                    {
                        if (rgn.End > parRange.Start) rgn.End = parRange.Start - 1;  // Bỏ qua dấu ngắt đoạn trước phương án trắc nghiệm                        
                        break;                                                       // Thoát ngay khi tìm thấy phương án trắc nghiệm đầu tiên
                    }
                    Marshal.ReleaseComObject(parRange);                              // Dọn dẹp COM ngay trong vòng lặp (Cực quan trọng)
                    Marshal.ReleaseComObject(par);
                }
            }
            catch { throw; }
            finally
            { 
                if (parRange != null) Marshal.ReleaseComObject(parRange);           // Dọn dẹp nốt những gì còn sót lại (do break hoặc exception)
                if (par != null) Marshal.ReleaseComObject(par);
                if (pars != null) Marshal.ReleaseComObject(pars);
            }

            return rgn;
        }
        public void setData_RichtextBox(Problem p, int index, RichTextBox rtBox, List<Problem> data)
        {
            // Hiển thị lên Tabpage Tìm kiếm. Có 3 chỗ kích hoạt tính năng này: 1)CellClick  2)ContentControlOnEnter 3)Chuyển tabpage                                                          
            Range rgn = null;            
            try
            {
                // Bước 2: Kiểm tra null và sự an toàn của Range rgn trước khi thao tác
                rgn = rgnOfproblem(p, index, data);
                if (rgn == null)
                {
                    rtBox.Clear();
                    return;
                }
                var x = getNguon(p, rgn);
                if (x.endIndex != -1 && x.endIndex < rgn.End) rgn.Start = x.endIndex;   //Nếu p không có Nguồn thì Item3==-1. Ngược lại, (Item2,Item3) là Range của Nguồn. Ta bỏ qua nguồn
                // Bước 3: Thực hiện chép rgn lên richtextBox. Trước tiên, ta lưu lại Clipboard để tránh việc nạp chồng dữ liệu đang chép
                //IDataObject oldData = System.Windows.Forms.Clipboard.GetDataObject();
                rtBox.Clear(); rgn.Copy();
                System.Windows.Forms.Application.DoEvents();            // Mẹo nhỏ: Thêm DoEvents để đảm bảo lệnh Copy của Word hoàn tất trước khi Paste
                rtBox.Paste(DataFormats.GetFormat(DataFormats.Rtf));    // Paste dạng RTF an toàn hơn Paste thường (tránh load các object OLE lạ)
                rtBox.ZoomFactor = 1.0f; rtBox.ZoomFactor = 0.85f;
                rtBox.Tag = p;                                          //Lưu vào Tag để thực hiện việc tìm kiếm sau này
                // TRẢ LẠI CLIPBOARD AN TOÀN - KHÔNG SỬ DỤNG CODE NÀY VÌ SẼ LÀM MÁY ĐƠ
                /*try
                {
                    if (oldData != null)
                        System.Windows.Forms.Clipboard.SetDataObject(oldData, true, 5, 100);    // copy: true (để data sống sau khi app tắt), retryTimes: 5 lần, retryDelay: 100ms
                    else
                        System.Windows.Forms.Clipboard.Clear();
                }
                catch { }   // Nuốt lỗi Clipboard ở đây. Nếu không trả lại được thì thôi, không làm hỏng app.       */                             
            }
            catch (Exception ex)
            {
                System.Windows.Forms.MessageBox.Show("Lỗi: " + ex.Message);
                rtBox.Tag = null;
            }
            finally
            {
                if (rgn != null) Marshal.ReleaseComObject(rgn);  //Dù ghi được câu vào Tag của rtBox hay không vẫn release rng do đây là đối tượng tạm thời sinh ra                                                
            }
        }
        private bool ValidID(string ID)
        {
            if (Regex.Match(ID, Resources.ID_pattern).Success) return true;
            if (Regex.Match(ID, Resources.pattern_Cau, RegexOptions.IgnoreCase).Success) return true;
            return false;
        }
        public int typeOfSelection(Word.Selection currSelect)
        {
           using (var com = new ComTracker())
           {                
                Range selRange = com.Track(currSelect.Range);
                Word.ContentControl parCC = com.Track(selRange.ParentContentControl);

                if (selRange == null || currSelect == null) return -1;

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
                        if (ValidID(ccRange.Text) && Math.Abs(ccRange.Start-selRange.Start)<=1)
                        {
                            return 0;
                        }
                    }
                }
                return -1;
            }            
        }
        public string getIDstring(List<System.Windows.Forms.ComboBox> cboCDB)
        {                        
            var cboPhanLoai = cboCDB[5];
            int type = cboPhanLoai.SelectedIndex;            
            if (type == 1) return "[#ĐS]"; // 2. Xử lý câu Đúng - Sai (Trường hợp đặc biệt)

            // 3. Kiểm tra 5 ComboBox đầu tiên (từ Lớp đến Mức độ): Bắt buộc phải chọn đủ
            if (cboCDB.Take(5).Any(cb => cb.SelectedValue == null)) return string.Empty;            
            string prefix = type == 0 ? "[" : type == 2 ? "[#TLN " : type == 3 ? "[#TL " : null;
            if (prefix == null) return string.Empty;

            return $"{prefix}{cboCDB[3].SelectedValue}.{cboCDB[4].SelectedValue}]";
        }
        //Nếu tồn tại 1 comboBox rỗng thì return. Nếu đủ các comboBox L-C-B-D-MD thì lấy chuỗi ID lưu ở comboBox 5 -> ID
        public void pushComboBox2(Problem p, List<System.Windows.Forms.ComboBox> comboBoxes2)
        {
            //Lấy đoạn văn đầu tiên chứa ID và lấy chuỗi nguồn từ p hoặc từ nguồn ghi phía sau ID (ưu tiên chuỗi này)
            Range rgn = null; Word.Paragraphs pars = null; Paragraph par = null; Range parRange = null; 
            Document Doc = null;
            try
            {
                Doc = p.Doc;
                rgn = Doc.Range(p.rgnOfID.Start, p.rgnOfID.End);
                pars = rgn.Paragraphs; par = pars[1]; parRange = par.Range;

                comboBoxes2[0].SelectedValue = p.valueOf("rating");
                comboBoxes2[1].Text = getNguon(p, parRange).nguon;
                comboBoxes2[2].SelectedValue = p.valueOf("nangluc");
            }
            catch { throw; }
            finally 
            { 
                if (parRange != null) Marshal.ReleaseComObject(parRange);
                if (par != null) Marshal.ReleaseComObject(par);
                if (pars != null) Marshal.ReleaseComObject(pars);
                if (rgn != null) Marshal.ReleaseComObject(rgn);
                if (Doc != null) Marshal.ReleaseComObject(Doc);
            }
            
        }
        public void pushComboBoxs1(string ID, int type, List<System.Windows.Forms.ComboBox> cboCBD)
        {
            foreach (var item in cboCBD) item.SelectedIndex = -1;
            cboCBD[5].SelectedIndex = type;            
            if (type == 1 || type == -1 || string.IsNullOrEmpty(ID)) return;   //Trong method lấy type của problem, type = -1 nghĩa là nó không nhận dạng được 
            
            try
            {                                
                string content = Regex.Replace(ID, @"[^0-9.]", ""); // Bước 1: Làm sạch ID, chỉ lấy phần nội dung bên trong ngoặc [].
                string[] parts = content.Split('.');                // Bước 2: Tách chuỗi dựa vào dấu chấm. Kết quả: mảng ["1", "2", "3", "4", "5"]
                
                int loopLimit = Math.Min(parts.Length, cboCBD.Count - 1);  // Bước 3: Duyệt và gán. Chạy đến khi hết dữ liệu (parts.Length) hoặc hết ComboBox
                string key = "";

                for (int i = 0; i < loopLimit; i++)
                {
                    if (i < 4) // 4 cấp đầu (Lớp, Chương, Bài...) -> Key cộng dồn
                    {                        
                        if (i == 0) key = parts[0];
                        else key += "." + parts[i];
                        cboCBD[i].SelectedValue = key;
                    }
                    else // Cấp cuối cùng (Mức độ) -> Chỉ lấy chính nó                                            
                        cboCBD[i].SelectedValue = parts[i];                    
                }
            }            
            catch
            {
                MessageBox.Show("ID không hợp lệ", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
        }
        public string cleanUp(Range rgn, Document Doc)      //Dùng trong nút Find của form
        {
            if (rgn == null) return string.Empty;
            string text = rgn.Text;
            Range contentRange = null;
            if (Doc != null)
            {
                contentRange = Doc.Content;
                contentRange.FormattedText = rgn;
                Doc.Activate();
                contentRange.Select();
                try
                {
                    Doc.Application.Run("MTCommand_TeXToggle");// Cố gắng chạy Macro. Nếu chạy thành công đến đây, cập nhật lại biến text thành dạng TeX
                    text = contentRange.Text;
                }
                catch   // Nếu lỗi (không có MathType, Macro bị disable...). Biến 'text' vẫn giữ giá trị gốc (rgn.Text) đã gán ở đầu hàm.
                {
                    System.Diagnostics.Debug.WriteLine("Macro failed");
                }
                finally
                {
                    if (contentRange != null) Marshal.ReleaseComObject(contentRange);
                }
            }
            // 3. Làm sạch chuỗi (Dùng StringBuilder cho nhanh)
            if (string.IsNullOrEmpty(text)) return string.Empty;
            StringBuilder sb = new StringBuilder(text.Length);
            foreach (char c in text)
            {
                // Kí tự Space, tab, newline... được coi là WhiteSpace. Chỉ cần lọc thêm ký tự bell (\a) (ASCII c=7) - Ký tự đặc biệt cuối ô Table
                if (char.IsWhiteSpace(c) || c == '\a' || c == 7) continue;  
                sb.Append(c);
            }
            return sb.ToString();
            /*Ghi chú: Hiệu năng: Cộng chuỗi trong vòng lặp (String Concatenation)
            Code của bạn: clean += text[i];
            Vấn đề: Trong C#, String là bất biến (immutable). Mỗi lần bạn +=, máy tính phải hủy chuỗi cũ, cấp phát vùng nhớ mới và copy dữ liệu sang. Nếu đoạn văn dài 1000 ký tự, máy tính phải làm việc này 1000 lần.
            Giải pháp: Dùng StringBuilder (nhanh gấp hàng trăm lần).*/
        }
        public bool isPlainText(Range range)    //Dùng để kiểm tra 1 range có thể add Contentcontrol lên nó không-Dùng ở CreateListCau
        {
            InlineShapes inlineShapes = null; ShapeRange shapeRange = null; Tables tables = null;
            try
            {
                inlineShapes = range.InlineShapes;
                shapeRange = range.ShapeRange;
                tables = range.Tables;
                if (inlineShapes.Count > 0) return false; // 1. Kiểm tra ảnh nằm trên dòng (InlineShapes)            
                if (shapeRange.Count > 0) return false;   // 2. Kiểm tra ảnh trôi nổi/Shape (ShapeRange)            
                if (tables.Count > 0) return false;       // 3. (Tùy chọn) Kiểm tra nếu Range chứa bảng (Table) - PlainText cũng không chứa được bảng
            }
            finally
            {
                if (inlineShapes != null) Marshal.ReleaseComObject(inlineShapes);
                if (shapeRange != null) Marshal.ReleaseComObject(shapeRange);
                if (tables != null) Marshal.ReleaseComObject(tables);
            }
            return true;
        }
        

        #endregion: CÁC LỆNH DÙNG CHUNG
        /*------------------------------------------------------------------------------------------------------*/
        #region CÁC THAO TÁC CHO CƠ SỞ DỮ LIỆU
        public void updateGrid(Problem p, BindingList<Problem> Binding)
        {
            int index = IndexOf(p, Binding);
            if (index == -1) return;
            Binding[index] = p;
        }
        public void add(ContentControl cc, string tagFromButton, List<Problem> data, BindingList<Problem> Binding)
        {
            // 1. Tạo đối tượng Problems (Check null an toàn hơn)
            Problem p = !string.IsNullOrEmpty(tagFromButton) ? new Problem(cc, tagFromButton) : new Problem(cc);

            Range ccRange = null;
            try
            {
                ccRange = cc.Range; // Tạo COM object 1 lần                
                int indexData = IndexOf(ccRange, data);               
                if (indexData >= 0 && indexData < data.Count)   // Logic: Nếu index nằm trong khoảng hợp lệ thì Insert, còn lại (cuối hoặc -1) thì Add
                    data.Insert(indexData, p);
                else
                    data.Add(p);                
                int indexBinding = IndexOf(ccRange, Binding);   // --- XỬ LÝ BINDING LIST (Độc lập) ---
                if (indexBinding >= 0 && indexBinding < Binding.Count)
                    Binding.Insert(indexBinding, p);
                else
                    Binding.Add(p);
            }
            catch {throw;}
            finally
            {                
                if (ccRange != null) Marshal.ReleaseComObject(ccRange);// 2. Dọn dẹp COM object (Quan trọng nhất)
                //Chú ý: Không giải phóng tham số đầu vào cc vì nó được lưu vào Problems p
            }
        }

        public void remove(ContentControl cc, List<Problem> data, BindingList<Problem> Binding) 
        {
            //Khi xóa 1 phần tử trong Grid (trưng bày) thì cũng phải xóa luôn trong LstProblem (Danh sách tổng) vì trong cách làm này, Grid và LstProblem là độc lập            
            int index = IndexOf(cc, data);
            if (index >= 0 && index <= data.Count - 1)            
                data.RemoveAt(index);
            
            int Gridindex = IndexOf(cc, Binding);                                    
            if (Gridindex >= 0 && Gridindex <= Binding.Count - 1 && Binding[Gridindex] != null)
            {
                Problem p = Binding[Gridindex];
                Binding.RemoveAt(Gridindex);
                p?.Dispose();
            }
                        
            //Dù Grid và LstProblem độc lập nhưng chúng trỏ chung đến 1 vùng nhớ là p. Do vậy chỉ cần Dispose p là được. Dispose thêm sẽ bị SAI     
        }
        private bool deleteSubID(Problem p, int index, List<Problem> data)
        {
            DialogResult result = MessageBox.Show("Xoá tất cả các SubID trong câu này?", "Thông báo", MessageBoxButtons.YesNo);
            Range rgn = null;
            try
            {
                if (result == DialogResult.Yes)
                {
                    rgn = rgnOfproblem(p, index, data);
                    foreach (ContentControl item in rgn.ContentControls)
                        if (item != null && item.Title.StartsWith("SubID")) item.Delete();
                    p.updateTag("SubID", "", "");
                    return true;
                }
            }
            catch { throw; } // Nếu có lỗi, thì ném lỗi ra ngoài để debug                                
            finally { if (rgn != null) Marshal.ReleaseComObject(rgn); }

            return false;
        }
        public void delete(Problem p, int index, List<Problem> data)
        {
            //Thao tác xoá range sẽ dẫn tới việc remove các ID, và sẽ xoá trên CSDL nên ta không cần quản việc này
            Range rgn = null; ContentControls ccs = null; Range ccRange = null;
            try
            {
                rgn = rgnOfproblem(p, index, data);
                ccs = rgn.ContentControls;                
                if (ccs.Count > 0)
                {
                    foreach (ContentControl cc in ccs)
                    {
                        ccRange = cc.Range;
                        if (ccRange.Start >= rgn.End) break;
                        cc.LockContentControl = false;  // Mở khóa "Không cho xóa"                        
                        cc.LockContents = false;        // Mở khóa "Không cho sửa nội dung" (đề phòng)
                        cc.Delete(true);                // Sẽ dẫn đến việc remove các ID và do đó Grid sẽ được cập nhật
                    }
                }
                rgn.Delete();                               // Xóa toàn bộ range của câu hỏi
            }
            catch { throw; } // Nếu có lỗi, thì ném lỗi ra ngoài để debug                                
            finally 
            {
                if (ccRange != null) Marshal.ReleaseComObject(ccRange);
                if (ccs != null) Marshal.ReleaseComObject(ccs);
                if (rgn != null) Marshal.ReleaseComObject(rgn); 
            }
        }
        
        public void update(int index, List<Problem> data, string newID) 
        {
            //Update ID của problem vừa rời đi (cũ) thành text của cc. Lệnh Update này còn được dùng trong nút Gán ID
            //newID: ID đang hiển thị trên ContentControl, oldID: ID đang nằm trong Tag của LstProblem[index]
            Problem p = data[index];
            string oldID = p.valueOf("ID");            
            if (!Regex.Match(newID, @"^\[#[DĐ]S\]",RegexOptions.IgnoreCase).Success && p.type == 1)       //Nếu ID được chuyển từ Đ-S sang dạng khác thì xoá hết SubID
            {                                
                if (!deleteSubID(p, index, data))                    //Nếu người dùng ấn "No" thì trả lại ID cũ, không cập nhật Tag
                {
                    p.IDText = oldID;                               //Lệnh gán này chỉ làm thay đổi Text của ID, không thay đổi Tag
                    return;
                }                
            }            
            p.updateTag("ID", newID, "");
            //p trỏ vào data[index] nên nếu giải phóng p sẽ dẫn đến lỗi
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

        #region CÁC HÀM XỬ LÝ ID CHO XML PROBLEM
        public void update(int index, List<XmlProblem> data, string newID)
        {
            //Update ID của problem vừa rời đi (cũ) thành text của cc. Lệnh Update này còn được dùng trong nút Gán ID
            //newID: ID đang hiển thị trên ContentControl, oldID: ID đang nằm trong Tag của LstProblem[index]
            XmlProblem p = data[index];
            string oldID = p.ValueOf("ID");
            /*if (!Regex.Match(newID, @"^\[#[DĐ]S\]", RegexOptions.IgnoreCase).Success && p.Type == 1)       //Nếu ID được chuyển từ Đ-S sang dạng khác thì xoá hết SubID
            {
                if (!deleteSubID(p, index, data))                    //Nếu người dùng ấn "No" thì trả lại ID cũ, không cập nhật Tag
                {
                    p.IDText = oldID;                               //Lệnh gán này chỉ làm thay đổi Text của ID, không thay đổi Tag
                    return;
                }
            }*/
            //p.updateTag("ID", newID, "");
            //p trỏ vào data[index] nên nếu giải phóng p sẽ dẫn đến lỗi
        }
        #endregion


    }

}
