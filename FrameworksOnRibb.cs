using IDCollectorAddIn.SubForms;
using Microsoft.Office.Interop.Word;
using Microsoft.Office.Tools.Word;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Diagnostics.PerformanceData;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Threading;
using System.Windows.Forms;
using static System.Windows.Forms.VisualStyles.VisualStyleElement.Window;
using Word = Microsoft.Office.Interop.Word;

namespace IDCollectorAddIn
{
    internal class FrameworksOnRibb
    {
        private FrameworksCommon _fwComm = new FrameworksCommon();
        public void CreateID()      //Nút Chuyển đổi ID-Text
        {            
            var vstoDoc = Globals.Factory.GetVstoObject(Globals.ThisAddIn.Application.ActiveDocument);
            Word.Selection currentSelection = Globals.ThisAddIn.Application.Selection;
            /*TH1: Nếu currentSelection nằm trong 1 contentControl thì gỡ bỏ nó*/
            Word.ContentControl parentCC = (currentSelection == null ? null : currentSelection.ParentContentControl);
            if (parentCC != null)
            {
                vstoDoc.Controls.Remove(parentCC.Tag);                    
                return;
            }
            /*TH2: Đặt vùng đưuọc chọn thành 1 contentControl. Chú ý: thuộc tính name không được trùng nhau*/
            currentSelection.Range.Font.Bold = 1;
            currentSelection.Range.Font.Color = WdColor.wdColorBlue;
            try
            {
                //Thêm 1 vsto PlainTextContentControl của Word và đặt một số thuộc tính để nhận dạng                
                string IDTag = currentSelection.Start.ToString()+"_"+currentSelection.End.ToString();
                PlainTextContentControl vstoControl = vstoDoc.Controls.AddPlainTextContentControl(currentSelection.Range,IDTag);
                // string uniqueTag = System.Guid.NewGuid().ToString(); -> Lệnh này lấy 1 hash string rất dài để làm mã nhận dạng cho ID (nhưng ở đây ta chưa cần)
                vstoControl.Title = "ID";
                vstoControl.Tag = IDTag; // IDTag cũng là name của ID ->Dùng để nhận dạng ID
                vstoControl.SetPlaceholderText(Text: "...");
                
                //Tạo mới 1 ID là 1 PlainTextContentControl nhưng có thêm các thuộc tính giám sát sự thay đổi giá trị
                /*Problems newItem = new Problems(vstoControl);
                newItem.PropertyChanged += (sender, e) => { MessageBox.Show("WOW"); };
                return newItem;  */              
            }
            catch (Exception ex)
            {
                System.Windows.Forms.MessageBox.Show("Lỗi tạo ID. Mã lỗi" + ex.Message,"Lỗi",MessageBoxButtons.OK,MessageBoxIcon.Error);
                return;
            }
        }

        public FormVSTO GetCurrentForm()
        {
            Word.Window activeWindow = null;
            try
            {
                // 1. Lấy ActiveWindow từ Application thay vì ActiveDocument để an toàn hơn. Nếu không có cửa sổ nào active, cái này trả về null hoặc throw COM Exception
                activeWindow = Globals.ThisAddIn.Application.ActiveWindow;  // Lưu vào biến để dọn dẹp ở lệnh finnaly cuối cùng
                if (activeWindow == null) return null;

                int activeHwnd = activeWindow.Hwnd;             // Lấy mã định danh cửa sổ đang active
                foreach (var taskPane in Globals.ThisAddIn.CustomTaskPanes) // 2. Duyệt qua danh sách TaskPane
                {
                    Word.Window tpWindow = null;                //Lại lưu vào biến để dọn dẹp sau
                    try
                    {                        
                        tpWindow = taskPane.Window as Word.Window;  // Lấy Window của TaskPane ra biến tạm để quản lý COM
                        if (tpWindow == null) continue;             // Kiểm tra xem TaskPane này có gắn với Window nào không (phòng trường hợp đã bị dispose)
                        if (tpWindow.Hwnd == activeHwnd)            // 3. So sánh chính xác bằng mã Hwnd thay vì so sánh Window của TaskPane và activeWindow
                            return taskPane.Control as FormVSTO;    // 4. Dùng 'as' để ép kiểu an toàn. Nếu không phải FormMain nó trả về null thay vì lỗi                    
                    }
                    finally
                    {                        
                        if (tpWindow != null) Marshal.ReleaseComObject(tpWindow);   // Dọn dẹp cục rác sinh ra trong vòng lặp ngay lập tức
                    }
                }
            }
            catch (System.Runtime.InteropServices.COMException)
            {                                
                return null;// Xử lý trường hợp không có tài liệu nào mở hoặc Word đang bận. Thường thì chỉ cần return null là đủ
            }
            catch (Exception ex)
            {                
                System.Diagnostics.Debug.WriteLine("Lỗi xảy ra khi lấy Form trong TaskPane: " + ex.Message); // Ghi Log lỗi nếu cần thiết
            }
            finally
            {                
                if (activeWindow != null) Marshal.ReleaseComObject(activeWindow);   // Dọn dẹp ActiveWindow ở cuối hàm
            }
            return null;        
        }

        public void CreateTask()
        {
            using (DiaglogGenTask diaglog = new DiaglogGenTask())
            {
                diaglog.Text = "Tạo đề từ câu được chọn trên (các) file đang mở. Chọn format của đề";
                if (diaglog.ShowDialog() != DialogResult.OK) return;
                List<(Problem p, Range rgnOfproblem)> tmp = new List<(Problem, Range)>();
                int[] CountType = new int[5];
                List<int> lengthID = new List<int>();                                       
                foreach (var item in Globals.ThisAddIn.CustomTaskPanes)  //Lấy dữ liệu từ các form đang mở      
                {
                    if (item != null && item.Title == "ID Collector")
                    {
                        FormVSTO form = item.Control as FormVSTO;
                        for (int k = 0; k < form.LstProblem.Count; k++)
                            if (form.LstProblem[k].selected)
                            {
                                Problem p = form.LstProblem[k];
                                Range rgnOfproblem = _fwComm.rgnOfproblem(p, k, form.LstProblem);                                
                                tmp.Add((p, rgnOfproblem)); // Sinh Range COM Object và nhét vào List, List này sẽ được dọn dẹp vào cuối cùng                                
                            }
                    }
                }

                tmp.Sort((x, y) => x.p.type.CompareTo(y.p.type));
                
                using (FrameworkGenTask _fwGentask = new FrameworkGenTask())    // 1. SỬ DỤNG USING TẠI ĐÂY ĐỂ TỰ ĐỘNG GỌI DISPOSE
                {
                    foreach (var item in tmp)
                    {
                        _fwGentask.original.Add(item.rgnOfproblem);
                        CountType[item.p.type]++;
                        lengthID.Add(item.p.rgnOfID.End - item.p.rgnOfID.Start);
                    }
                    _fwGentask.lengthID = lengthID;
                    _fwGentask.Count = CountType;
                    using (ProgressForm progressForm = new ProgressForm())
                    {
                        progressForm.Show();
                        try
                        {
                            //await System.Threading.Tasks.Task.Run(() => _fwGentask.CreateTask(progressForm, diaglog.MyChoice));
                            //Nếu để lệnh await trên thì _fwGentask.CreateTask() sẽ chạy trên luồng nền. Và sẽ không cần lệnh form.Refresh() trong CreateTask()
                            //Lệnh dưới đây bắt buộc CreateTask() phải chạy trên luồng chính (Word đang chạy). Nếu sử dụng luồng nền, hiệu năng cực kì chậm 
                            _fwGentask.CreateTask(progressForm);
                        }
                        finally
                        {                          
                        tmp.Clear(); // Vì các Range trong tmp đã được trỏ vào _fwGentask.original, chỉ cần để _fwGentask dọn dẹp là đủ. Ta chỉ dọn dẹp cái List của C# 
                        }
                    }
                }                   //Khi thoát khỏi khối này, _fwGentask tự dọn sạch original và solving!
            }
        }
        public void ShuffleOnTask()
        {
            FrameworksOnCompleteTask _fwOnComplete = new FrameworksOnCompleteTask();
            Word.Document Doc = null;
            Range content = null;
            List<Range> LstProblem = null;
            List<int> lengthID = null;
            int[] Count = null;
            List<Range> headerRange = null;
            try
            {
                Doc = Globals.ThisAddIn.Application.ActiveDocument;
                content = Doc.Content;
                (LstProblem, lengthID, Count, headerRange) = _fwOnComplete.CreateListsItems(content);
                if (LstProblem == null) return;
                using (FrameworkGenTask _fwGentask = new FrameworkGenTask())
                {
                    _fwGentask.original = LstProblem;
                    _fwGentask.lengthID = lengthID;
                    _fwGentask.Count = Count;

                    using (DiaglogShuffle diaglog = new DiaglogShuffle())
                    {
                        // Lắng nghe sự kiện bấm nút của DiaglogShuffle. Khi nút "Tạo đề mẫu" hoặc "Trộn đề" được bấm, sự kiện createTask_Clicked sẽ
                        // xảy ra. Nó sẽ lấy các tham số đã lưu của form DiaglogShuffle để thực hiện tạo đề
                        diaglog.createTask_Clicked += (sender, args) =>
                        {
                            int ExamCount = diaglog.ExamCount;
                            string[] allExamCode = diaglog.ExamCode.Split(';');    //Đây là danh sách tất cả các mã đề
                            _fwGentask.savepath = diaglog.SavePath;
                            _fwGentask.choice = diaglog.MyChoice;
                            for (int i = 0; i < ExamCount; i++)
                            {
                                using (ProgressForm progressForm = new ProgressForm())
                                {
                                    progressForm.Show();
                                    try
                                    {
                                        _fwGentask.ExamCode = allExamCode[i];       //Đề thứ i thì lấy chuỗi mã đề thứ i
                                        _fwGentask.CreateTask(progressForm);
                                    }
                                    catch (Exception ex)
                                    {
                                        throw new Exception($"Lỗi khi xử lý Câu {i + 1} " + ex.Message);
                                    }
                                }
                            }
                            if (diaglog.MyChoice > 2)   //Nếu tạo đề mẫu thì MyChoice = 2. Điều này tương đương với trộn đề mà không chọn 2 option shuffle
                            {
                                DialogResult respond = MessageBox.Show($"Tạo thành công {ExamCount} đề. Mở thư mục lưu đề?", "Thông báo", MessageBoxButtons.YesNo, MessageBoxIcon.Information);
                                if (respond == DialogResult.Yes && Directory.Exists(diaglog.SavePath))
                                    Process.Start("explorer.exe", diaglog.SavePath);    // 2. Mở thư mục bằng Windows Explorer
                            }

                        };
                        var labels = diaglog.groupBox2.Controls.OfType<System.Windows.Forms.Label>().OrderBy(x => x.Name).ToList();
                        for (int i = 0; i < labels.Count; i++) labels[i].Text += " " + Count[i].ToString();
                        diaglog.ShowDialog();
                    }
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            finally
            {
                if (LstProblem != null)
                {
                    for (int i = LstProblem.Count - 1; i >= 0; i--)
                        if (LstProblem[i] != null) Marshal.ReleaseComObject(LstProblem[i]);
                    LstProblem.Clear();
                    LstProblem = null;
                }

                if (content != null) Marshal.ReleaseComObject(content);
                if (Doc != null) Marshal.ReleaseComObject(Doc);
                GC.Collect(); GC.WaitForPendingFinalizers();
                GC.Collect(); GC.WaitForPendingFinalizers();
            }                   
        }
        public void format_Task()
        {
            FrameworksOnCompleteTask _fwOnComplete = new FrameworksOnCompleteTask();
            Word.Document Doc = null;
            Range content = null;
            List<Range> LstProblem = null;            
            List<int> lengthID = null;
            int[] Count = null;
            List<Range> headerRange = null;
            try
            {
                Doc = Globals.ThisAddIn.Application.ActiveDocument;
                content = Doc.Content;
                (LstProblem, lengthID, Count, headerRange) = _fwOnComplete.CreateListsItems(content);
                if (LstProblem == null) return;

                /*Range residual = LstProblem[0].Duplicate;    //List LstProblem không lấy chuỗi "PHẦN I:.." trên file gốc. Do đo đây là phần bị thừa
                residual.Collapse(WdCollapseDirection.wdCollapseStart);
                foreach (int item in startOfParts)
                {
                    if (item != -1 && item < residual.Start)
                    {
                        residual.Start = item;
                        residual.Delete();
                        break;
                    }
                }
                if (residual != null) Marshal.ReleaseComObject(residual);
*/
                using (FrameworkGenTask _fwGentask = new FrameworkGenTask())
                {
                    _fwGentask.original = LstProblem;
                    _fwGentask.lengthID = lengthID;
                    _fwGentask.Count = Count;
                    _fwGentask.choice = 0;          //Chỉ chuẩn hoá đề, không tạo bảng đáp án
                    Range result = Doc.Range(LstProblem[0].Start, LstProblem[LstProblem.Count - 1].End);  //Xét từ Câu 1 đến Câu cuối trên đề gốc, gán vào outerRange -> outerRange!=null

                    _fwGentask.outerRange = result; //Khi có outer Range, phần CreateTask cũng không chèn chuỗi "HẾT" vào cuối luôn mà phụ thuộc đề gốc
                    _fwGentask.CreateTask(null);    //Tạo đề nhưng không hiện form progress                
                    _fwGentask.formatPage(Doc);
                    Word.ParagraphFormat paraFmt = result.ParagraphFormat;
                    paraFmt.Alignment = WdParagraphAlignment.wdAlignParagraphJustify;
                    if (paraFmt != null) Marshal.ReleaseComObject(paraFmt);
                    if (result != null) Marshal.ReleaseComObject(result);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            finally
            {
                if (LstProblem != null)
                {
                    for (int i = LstProblem.Count - 1; i >= 0; i--)
                        if (LstProblem[i] != null) Marshal.ReleaseComObject(LstProblem[i]);
                    LstProblem.Clear();
                    LstProblem = null;
                }                

                if (content != null) Marshal.ReleaseComObject(content);
                if (Doc != null) Marshal.ReleaseComObject(Doc);
                GC.Collect(); GC.WaitForPendingFinalizers();
                GC.Collect(); GC.WaitForPendingFinalizers();
            }            
        }



        public void merge()
        {
            FrameworksOnCompleteTask _fwOnComplete = new FrameworksOnCompleteTask();
            Word.Document Doc = null;
            Range content = null;            
            try
            {
                Doc = Globals.ThisAddIn.Application.ActiveDocument;
                content = Doc.Content;                
                _fwOnComplete.mergeAnswerAndSolving(content);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            finally
            {                
                if (content != null) Marshal.ReleaseComObject(content);
                if (Doc != null) Marshal.ReleaseComObject(Doc);
                GC.Collect(); GC.WaitForPendingFinalizers();
                GC.Collect(); GC.WaitForPendingFinalizers();
            }

        }
    }
}
