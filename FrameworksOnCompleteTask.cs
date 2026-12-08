using DocumentFormat.OpenXml.Office2010.Ink;
using IDCollectorAddIn.Properties;
using IDCollectorAddIn.SubForms;
using IDCollectorAddIn.SubFrameworks;
using Microsoft.Office.Interop.Word;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.IO.Ports;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Runtime.Remoting.Messaging;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Windows.Forms.VisualStyles;
using static System.Windows.Forms.VisualStyles.VisualStyleElement.ProgressBar;
using static System.Windows.Forms.VisualStyles.VisualStyleElement.Status;
using Word = Microsoft.Office.Interop.Word;
namespace IDCollectorAddIn
{
    internal class FrameworksOnCompleteTask
    {
        readonly Regex regexPattern = new Regex(@"^(?:(?<phan>PHẦN\s+(?<stt>I|II|III|IV)(?:\s*[:.]|\s*[\r\n\v]+|\s*$))|(?<cau>CÂU\s{1,3}\d+\s*[:.)])|(?<het>[\s\-]*HẾT[\s\-]*$)|(?<bangDA>[\s\-]*BẢNG\s+ĐÁP\s+ÁN[\s\-]*$)" +
        @"|(?<bangID>[\s\-]*BẢNG\s+ID[\s\-]*$))", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        /// <summary>
        /// Trả về 1 tuple gồm: danh sách Range các Câu [n], độ dài chuỗi "Câu [n]" tương ứng, Range của các header, Count: Số câu mỗi phần
        /// Cách lấy dữ liệu kiểu này nhằm dự phòng trường hợp người dùng đặt đề thi không theo thứ tự PHẦN I -> PHẦN II ... thì vẫn xử lý được
        /// </summary>                 
        public (List<Range>, List<int>, int[], List<Range>) CreateListsItems(Range rgn, bool getLowerItems = false)
        {
            List<Range> problemRange = new List<Range>();
            List<Range> headerRange = new List<Range>();        // headerRange: Range của header (PHẦN, BẢNG ĐÁP ÁN, BẢNG ID.... Cái này dùng để định vị nhanh cho phần ghép đáp án
            List<int> lstLengthIDs = new List<int>();           // Đổi tên để không trùng với tên biến trong Tuple

            int[] Count = new int[5];                           // Count[i]: Số câu thuộc PHẦN i
            List<(Range rangeObj, int Length, int Type, bool IsCau)> temp = new List<(Range, int, int, bool)>();

            bool FLAG_hasEndstring = false;

            using (var com = new ComTracker())
            {
                Document doc = com.Track(rgn.Document);
                if (doc == null) return (problemRange, lstLengthIDs, Count, headerRange);

                doc.ConvertNumbersToText();
                Paragraphs pars = com.Track(rgn.Paragraphs);
                int totalParagraphs = pars.Count;
                int type = -1;

                for (int i = 1; i <= totalParagraphs; i++)
                {
                    Paragraph currentPar = com.Track(pars[i]); Range parRange = com.Track(currentPar.Range); string parText = parRange.Text;                    
                    Match match = regexPattern.Match(parText);
                    if (match.Success)
                    {
                        // Kiểm tra Câu.. hoặc tiêu đề có nằm trong Bảng không. Nếu có thì ném lỗi để yêu cầu chuẩn hóa đề
                        if ((bool)parRange.Information[WdInformation.wdWithInTable] && getLowerItems)                        
                            throw new Exception($"Lỗi cấu trúc đề: '{match.Value.Trim()}' đang nằm trong bảng. Cần đưa ra ngoài bảng hoặc dùng chức năng chuẩn hóa đề.");
                        bool isCau = false;
                        if (match.Groups["phan"].Success)
                        {
                            switch (match.Groups["stt"].Value.ToUpper())
                            {
                                case "I": type = 0; break;
                                case "II": type = 1; break;
                                case "III": type = 2; break;
                                case "IV": type = 3; break;
                            }
                        }
                        else if (match.Groups["cau"].Success)
                        {
                            if (type == -1)     //Nếu bắt được chuỗi "Câu...: nhưng không có phần nào chứa nó thì ném lỗi, com tự dọn parRange và currentPar                                
                            {
                                throw new Exception($"Lỗi cấu trúc đề. {match.Groups["cau"].Value} không thuộc phần nào cả");  // Ném lỗi để báo người dùng biết dòng nào đang sai cấu trúc
                            }
                            isCau = true;       // Hợp lệ, đánh dấu đây là Câu thuộc loại type ở phía trên
                        }
                        else if (match.Groups["het"].Success || match.Groups["bangDA"].Success || match.Groups["bangID"].Success)
                        {
                            type = -1;
                            parRange.End = parRange.Start + match.Length;
                            temp.Add((parRange, match.Length, type, false));          // KHÔNG Duplicate Range vì phía dưới có lệnh Duplicate các Range này vào các List kết quả
                            if (!getLowerItems)                 // TH1: Không xét phần ĐÁP ÁN, LỜI GIẢI.. thì break ngay nếu gặp "HẾT", "BẢNG ĐÁP ÁN" hoặc "BẢNG ID"
                            {
                                FLAG_hasEndstring = true;       //Nếu gặp chuỗi "HẾT", ghi nhận Range này và isCau = false                                                                    
                                break;                          //break -> Khối using sẽ tự dọn Range
                            }
                            //TH2: Nếu xét từ phần sau chữ "HẾT" (hoặc từ vị trí kết thúc của câu cuối) thì chỉ break nếu gặp chữ "HẾT"
                            else if (match.Groups["het"].Success)
                            {
                                FLAG_hasEndstring = true;       //Nếu gặp chuỗi "HẾT", ghi nhận Range này và isCau = false                                                                    
                                break;                          //break -> Khối using sẽ tự dọn Range
                            }
                            continue;                           // Đã Add vào temp, bỏ qua lệnh Add bên dưới để tránh trùng lặp
                        }
                        parRange.End = parRange.Start + match.Length;     // Cắt Range đúng bằng độ dài match (cho cả PHẦN và CÂU)
                        temp.Add((parRange, match.Length, type, isCau));  // Không Duplicate vì phía dưới có lệnh Duplicate vào List kết quả
                    }
                    else
                    {
                        com.Release(ref parRange);   // Nếu không match được -> Rác không xài thì giải phóng ngay
                        com.Release(ref currentPar);
                    }
                }
                // XỬ LÝ KẾT THÚC ĐỀ: Nếu không có chuỗi "HẾT", cần thêm 1 Range giữ vị trí Enddoc
                if (!FLAG_hasEndstring)
                {
                    Range endDoc = com.Track(doc.Content);
                    endDoc.Collapse(WdCollapseDirection.wdCollapseEnd);
                    temp.Add((endDoc, -1, -1, false));
                }
                for (int i = 0; i < temp.Count - 1; i++)    // Kéo dài Range của tất cả các mục. Mục "HẾT", "PHẦN..." vẫn còn giá trị nên phải giữ               
                    temp[i].rangeObj.End = temp[i + 1].rangeObj.Start;

                // Sắp xếp các CÂU theo Type (OrderBy là Stable Sort, giữ nguyên thứ tự gốc của các câu cùng Type)
                foreach (var p in temp.OrderBy(item => item.Type))
                {
                    if (p.rangeObj == null) continue;
                    if (p.IsCau)
                    {
                        problemRange.Add(p.rangeObj.Duplicate);
                        lstLengthIDs.Add(p.Length);
                        Count[p.Type]++;
                    }
                    else
                        headerRange.Add(p.rangeObj.Duplicate);  // Clone qua header nên nếu đã xóa ở temp thì header vẫn giữ nó                                                                                                                               
                }
            }
            return (problemRange, lstLengthIDs, Count, headerRange);
        }

        public List<List<string>> get_answer(Range DARange, List<Range> headerLower, ComTracker com)
        {
            string[] rawData = { "", "", "" };      // Lưu chuỗi "1;A*2;B*..." cho Phần I, II, III

            foreach (Range header in headerLower)
            {
                if (string.IsNullOrEmpty(header?.Text) || header.Start < DARange.Start || header.Start > DARange.End) continue;                

                Match m = regexPattern.Match(header.Text);
                if (!m.Groups["phan"].Success) continue;

                string stt = m.Groups["stt"].Value.ToUpper();
                int idx = stt == "I" ? 0 : stt == "II" ? 1 : stt == "III" ? 2 : -1;
                if (idx == -1) continue;

                Tables tables = com.Track(header.Tables);
                if (tables.Count == 0) { com.Release(ref tables); continue; }

                Table tbl = com.Track(tables[1]);        // Lấy bảng đầu tiên kề dưới chuỗi "PHẦN I, PHẦN II,...        
                Rows rows = com.Track(tbl.Rows); Columns cols = com.Track(tbl.Columns);
                int rowCount = rows.Count, colCount = cols.Count;
                if (rowCount % 2 == 1) 
                    throw new Exception($"Lỗi cấu trúc Bảng đáp án {m.Groups["phan"].Value}");  // Ném lỗi để báo người dùng biết dòng nào đang sai cấu trúc

                string GetCellText(int r, int c)        //Hàm cục bộ để lấy và làm sạch dữ liệu trên 1 ô
                {
                    Cell cell = com.Track(tbl.Cell(r, c));
                    Range cellRange = com.Track(cell.Range);
                    string text = cellRange.Text?.TrimEnd('\r', '\a').Trim() ?? string.Empty;
                    com.Release(ref cellRange); com.Release(ref cell);
                    return text;
                }
                for (int r = 1; r < rowCount; r += 2)       //Đọc bảng đáp án theo từng cụm 2 hàng. Ô trên hàng 1-> stt câu , ô hàng 2 -> chuỗi đáp án
                    for (int c = 2; c <= colCount; c++)
                    {
                        string cau = Regex.Match(GetCellText(r, c), @"\d+").Value;
                        if (!string.IsNullOrEmpty(cau)) rawData[idx] += $"{cau};{GetCellText(r + 1, c)}*";  // Nối chuỗi dữ liệu lại để được dạng 1;A*2;B hoặc 1;ĐSSS...                        
                    }
                com.Release(ref cols); com.Release(ref rows); com.Release(ref tbl); com.Release(ref tables);
            }

            // Tách chuỗi, sort tăng dần theo số câu và trả về List<List<string>>
            return rawData.Select(s => s.Split(new[] { '*' }, StringSplitOptions.RemoveEmptyEntries)
            .Select(p => p.Split(';')).OrderBy(p => int.Parse(p[0])).Select(p => p.Length > 1 ? p[1] : "").ToList()).ToList();
        }
        public void UnderlineAnswers(List<Range> lstCau, List<int> lengthUpper, int[] CountUpper, List<List<string>> answers, ComTracker com)
        {
            if (answers == null || answers.Count == 0) return;
            void SetUnderline(Range target)     // Hàm cục bộ để xử lý việc gạch chân 1 đáp án
            {
                if (target == null) return;
                Font font = com.Track(target.Font);
                font.Underline = WdUnderline.wdUnderlineSingle;
                com.Release(ref font);
            }                        
            using (FrameworkGenTask _fwGentask = new FrameworkGenTask())
            {
                int partStartIdx = 0;
                for (int type = 0; type <= 2; type++)   // Chỉ gạch chân phương án cho Phần I (type = 0) và Phần II (type = 1)
                {
                    int qCount = CountUpper[type];
                    if (qCount == 0) continue;

                    if (type < answers.Count && answers[type] != null)
                    {
                        int limit = Math.Min(qCount, answers[type].Count);
                        for (int qIdx = 0; qIdx < limit; qIdx++)            // Xét câu qIdx trên bảng đáp án
                        {
                            string ans = answers[type][qIdx]?.Trim().ToUpper(); // Lấy đáp án được ghi trên bảng. Nếu câu không có đáp án -> bỏ qua
                            if (string.IsNullOrEmpty(ans)) continue;    

                            int cauIdx = partStartIdx + qIdx;               // Tịnh tiến câu này đến vị trí tương ứng trên lstCau
                            Range[] parts = _fwGentask.setpartsOnproblem(lstCau[cauIdx], type, lengthUpper[cauIdx]);                            
                            if (parts == null) continue;
                            foreach (Range r in parts) com.Track(r);        // Phải track các Range trong parts
                            try
                            {
                                switch (type)
                                {
                                    case 0: int optIdx = ans[0] - 'A' + 1;
                                            if (optIdx >= 1 && optIdx <= 6) SetUnderline(parts[optIdx]); 
                                            break;
                                    case 1: for (int k = 0; k < ans.Length && k < 6; k++)                                    
                                                if (ans[k] == 'Đ' || ans[k] == 'D') SetUnderline(parts[k + 1]);   
                                            break;
                                    case 2: Range dest = com.Track((parts[7]?? parts[9]).Duplicate);
                                            dest.MoveEndWhile(" \t\r\n\v", WdConstants.wdBackward);
                                            if (parts[7] == null) dest.Collapse(WdCollapseDirection.wdCollapseEnd);
                                            dest.Text = (parts[7] == null ? "\rĐáp án: " : "Đáp án: ") + ans;
                                            break;
                                }
                                
                            }
                            finally
                            {
                                for (int p = 0; p < parts.Length; p++)
                                    if (parts[p] != null) com.Release(ref parts[p]);
                            }
                        }
                    }
                    partStartIdx += qCount; // Luôn tịnh tiến đúng tổng số câu của phần sang phần kế tiếp
                }
            }
        }
        public void MergeSolutions(List<Range> lstCau, List<int> lengthUpper, int[] CountUpper,List<Range> lstLoigiai, List<int> lengthLower, int[] CountLower,ComTracker com)
        {
            if (lstCau == null || lstLoigiai == null || lstLoigiai.Count == 0) return;
            int upperOffset = 0, lowerOffset = 0;
            using (FrameworkGenTask _fwGentask = new FrameworkGenTask())
            {
                for (int type = 0; type < 4; type++)
                {
                    int qCount = CountUpper[type], solCount = CountLower[type];

                    for (int i = 0; i < solCount && qCount > 0; i++)
                    {
                        Range solRange = lstLoigiai[lowerOffset + i];
                        int solLen = lengthLower[lowerOffset + i];
                        string solLabel = solRange.Text.Substring(0, solLen).TrimEnd(':', '.', ')', ' ');

                        // Tìm câu hỏi tương ứng ở phần trên; câu nào không có lời giải ở dưới sẽ không bao giờ lọt vào đây
                        var target = lstCau.Skip(upperOffset).Take(qCount).Select((cau, idx) => new { cau, len = lengthUpper[upperOffset + idx] })
                            .FirstOrDefault(x => x.cau.Text.Substring(0, x.len).TrimEnd(':', '.', ')', ' ').Equals(solLabel, StringComparison.OrdinalIgnoreCase));

                        if (target == null) continue;

                        // Kiểm tra phần nội dung lời giải sau nhãn "Câu n:", nếu để trống thì cũng bỏ qua
                        Range body = com.Track(solRange.Duplicate);
                        body.Start += solLen;
                        body.MoveStartWhile(" \t\r\n\v", WdConstants.wdForward);
                        body.MoveEndWhile(" \t\r\n\v", WdConstants.wdBackward);
                        if (body.Start >= body.End) { com.Release(ref body); continue; }

                        Range[] parts = _fwGentask.setpartsOnproblem(target.cau, type, target.len);
                        if (parts == null) { com.Release(ref body); continue; }

                        // Đăng ký toàn bộ phần tử của parts vào ComTracker trước khi sử dụng
                        for (int p = 0; p < parts.Length; p++)
                            if (parts[p] != null) com.Track(parts[p]);

                        try
                        {
                            Range dest = com.Track((parts[8] ?? parts[9]).Duplicate);
                            dest.MoveEndWhile(" \t\r\n\v", WdConstants.wdBackward);
                            if (parts[8] == null) dest.Collapse(WdCollapseDirection.wdCollapseEnd);

                            dest.Text = parts[8] == null ? "\rLời giải: " : "Lời giải: ";

                            Range lbl = com.Track(dest.Duplicate);
                            if (parts[8] == null) lbl.Start += 1;
                            lbl.End = lbl.Start + 9;
                            Font f = com.Track(lbl.Font);
                            f.Bold = 1;
                            f.Color = WdColor.wdColorPink;
                            com.Release(ref f); com.Release(ref lbl);

                            dest.Collapse(WdCollapseDirection.wdCollapseEnd);
                            dest.FormattedText = body.FormattedText;
                            com.Release(ref dest);
                        }
                        finally
                        {
                            com.Release(ref body);
                            for (int p = 0; p < parts.Length; p++)
                                if (parts[p] != null) com.Release(ref parts[p]);
                        }
                    }

                    upperOffset += qCount;
                    lowerOffset += solCount;
                }
            }
        }
        public void mergeAnswerAndSolving(Range rgn)
        {
            using (var com = new ComTracker())
            {
                var (lstCau, lengthUpper, CountUpper, headerUpper) = CreateListsItems(rgn);  // lstCau đang xếp thứ tự các câu theo type và theo trật tự xuất hiện trên Word
                if (lstCau == null || headerUpper == null || lengthUpper == null || CountUpper == null) return;
                foreach (var cau in lstCau) com.Track(cau);
                foreach (var header in headerUpper) com.Track(header);

                Document doc = com.Track(rgn.Document); Range docContent = com.Track(doc.Content);
                if (string.IsNullOrEmpty(headerUpper[0].Text)) return; // Điểm dừng là endDoc -> không có phần đáp án
                Match match = regexPattern.Match(headerUpper[0].Text);

                Range lowerRange = com.Track(rgn.Duplicate);
                lowerRange.Start = match.Groups["het"].Success? headerUpper[0].End : headerUpper[0].Start;  // Nếu có dòng "-HẾT-", mốc bắt đầu của lowerRange là dòng kề sau chữ HẾT
                if (lowerRange.Start >= rgn.End) return;                // Trường hợp "-HẾT-" nằm ở cuối file ->return

                var (lstLoigiai, lengthLower, CountLower, headerLower) = CreateListsItems(lowerRange, true);  // Tạo list các mục ở phía dưới đề bài
                foreach (var cau in lstLoigiai) com.Track(cau);
                foreach (var header in headerLower) com.Track(header);

                Range DARange = headerLower.FirstOrDefault(r => regexPattern.Match(r.Text).Groups["bangDA"].Success);   //Không sinh rác COM trong LINQ
                if (DARange == null) throw new Exception($"Lỗi cấu trúc đề. Không tìm thấy chuỗi 'BẢNG ĐÁP ÁN'" );
                DARange.End = docContent.End;   // Đáp án được xét từ dòng "BẢNG ĐÁP ÁN" đến cuối file. Điều chỉnh DARang.End nếu tìm thấy "BẢNG ID"
                Range tableIDRange = headerLower.FirstOrDefault(r => regexPattern.Match(r.Text).Groups["bangID"].Success);
                if (tableIDRange != null && tableIDRange.Start > DARange.Start)
                    DARange.End = tableIDRange.Start;
                
                var answerTable = get_answer(DARange, headerLower, com);                //answerTable[0]: List các đáp án [A,B,C..]; answerTable[1]: [ĐSSS, SĐSS...]
                UnderlineAnswers(lstCau, lengthUpper, CountUpper, answerTable, com);    //Gạch chân các đáp án đọc được từ bảng answerTable 
                MergeSolutions(lstCau, lengthUpper, CountUpper, lstLoigiai, lengthLower, CountLower, com);
            }
        }

        // Bảng ID. Thuật toán tương tự như việc lấy bảng đáp án nhưng đơn giản hơn vì không sử dụng hàm createListsItem
        /*public List<List<string>> get_id(List<Range> headerLower, ComTracker com)
        {
            string[] rawData = { "", "", "", "" };
            bool inIdZone = false;

            for (int k = 0; k < headerLower.Count; k++)
            {
                Range header = headerLower[k];
                if (string.IsNullOrEmpty(header?.Text)) continue;

                Match m = regexPattern.Match(header.Text);
                if (m.Groups["bangID"].Success) { inIdZone = true; continue; }
                if (inIdZone && (m.Groups["bangDA"].Success || m.Groups["het"].Success)) break;
                if (!inIdZone || !m.Groups["phan"].Success) continue;

                string stt = m.Groups["stt"].Value.ToUpper();
                int idx = stt == "I" ? 0 : stt == "II" ? 1 : stt == "III" ? 2 : stt == "IV" ? 3 : -1;
                if (idx == -1) continue;

                // Kéo vùng từ ngay sau dòng "PHẦN ..." tới trước mốc header kế tiếp để ôm trọn bảng
                Range sectionRange = com.Track(header.Duplicate);
                sectionRange.Start = header.End;
                sectionRange.End = (k + 1 < headerLower.Count) ? headerLower[k + 1].Start : header.StoryLength - 1;

                Tables tables = com.Track(sectionRange.Tables);
                if (tables.Count == 0)
                {
                    com.Release(ref tables);
                    com.Release(ref sectionRange);
                    continue;
                }

                Table tbl = com.Track(tables[1]);         
                Rows rows = com.Track(tbl.Rows);
                Columns cols = com.Track(tbl.Columns);
                int rowCount = rows.Count, colCount = cols.Count;

                string GetCellText(int r, int c)
                {
                    Cell cell = com.Track(tbl.Cell(r, c));
                    Range cellRange = com.Track(cell.Range);
                    string text = cellRange.Text?.TrimEnd('\r', '\a').Trim() ?? string.Empty;
                    com.Release(ref cellRange); com.Release(ref cell);
                    return text;
                }

                int step = idx == 1 ? 5 : 2; // Phần II có 1 hàng Câu + 4 hàng ID; các phần khác 1 hàng Câu + 1 hàng ID
                for (int r = 1; r < rowCount; r += step)
                {
                    for (int c = 2; c <= colCount; c++)
                    {
                        string cau = Regex.Match(GetCellText(r, c), @"\d+").Value;
                        if (string.IsNullOrEmpty(cau)) continue;

                        string idVal = idx == 1
                            ? string.Join(";", Enumerable.Range(1, Math.Min(4, rowCount - r)).Select(k => GetCellText(r + k, c)))
                            : GetCellText(r + 1, c);

                        rawData[idx] += $"{cau}|{idVal}*";
                    }
                }

                com.Release(ref cols); com.Release(ref rows); com.Release(ref tbl); com.Release(ref tables);
            }

            return rawData.Select(s => s
                .Split(new[] { '*' }, StringSplitOptions.RemoveEmptyEntries)
                .Select(p => p.Split('|'))
                .OrderBy(p => int.Parse(p[0]))
                .Select(p => p.Length > 1 ? p[1] : "")
                .ToList()
            ).ToList();
        }*/
    }
}
                    
            
            


     