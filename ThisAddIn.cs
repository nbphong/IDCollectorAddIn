using Microsoft.Office.Tools.Word;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Xml.Linq;
using Office = Microsoft.Office.Core;
using Word = Microsoft.Office.Interop.Word;

namespace IDCollectorAddIn
{
    public partial class ThisAddIn
    {        
        private void ThisAddIn_Startup(object sender, System.EventArgs e)
        {
            //Globals.ThisAddIn.Application.DocumentBeforeClose += Application_DocumentBeforeClose;            
        }

        private void Application_DocumentBeforeClose(Word.Document Doc, ref bool Cancel)
        {
            /*for (int i = Globals.ThisAddIn.CustomTaskPanes.Count - 1; i >= 0; i--)
            {
                var pane = Globals.ThisAddIn.CustomTaskPanes[i];
                try
                {
                    var form = pane.Control as FormVSTO;                    
                    if (form == null)   // Trường hợp A: Nếu lấy ra null -> Pane rỗng hoặc sai kiểu -> Xóa luôn cho sạch rác
                    {
                        Globals.ThisAddIn.CustomTaskPanes.RemoveAt(i);
                        continue;
                    }
                    // Trường hợp B: So sánh biến Doc CỦA BẠN với Doc ĐANG ĐÓNG. Đây là so sánh tham chiếu biến trong C#, cực kỳ an toàn.
                    // Gemini nhận xét rằng lệnh if (pane.Window == Doc.ActiveWindow) nguy hiểm vì pane.Window trả về một đối tượng Wrapper (vỏ bọc). Doc.ActiveWindow trả về một đối tượng Wrapper khác.
                    // Dù cả 2 đều trỏ về cùng một cửa sổ Word, nhưng trong C#, phép so sánh == giữa 2 object này có thể trả về FALSE (do chúng là 2 tham chiếu bộ nhớ khác nhau trong .NET).                    
                    if (form.Doc == Doc || (form.Doc != null && form.Doc.Name == Doc.Name))
                    {
                        bool userSaveFile = Doc.Saved;
                        form.ClearContentControls();    // Thực hiện dọn dẹp ContentControl dư thừa khi ta lấy danh sách câu theo Câu <n> (Hành động này sẽ làm Doc.Saved tự động chuyển thành false)
                        if (!Doc.ReadOnly && !string.IsNullOrEmpty(Doc.Path) && userSaveFile)
                            Doc.Save();                 // Lệnh này sẽ lưu đè file trên đĩa -> Người dùng sẽ không bị hỏi Save nữa, còn nếu người dùng chưa lưu thì cửa số lưu file sẽ bật lên

                        form.Dispose();                 // Trước khi xóa Pane, gọi hàm dọn dẹp biến Word và các biến khác bên trong FormMain                        
                        Globals.ThisAddIn.CustomTaskPanes.RemoveAt(i);// Xóa TaskPane
                        break;                          // Vì quy tắc 1 Doc - 1 Form, nên tìm thấy rồi thì xóa và Break luôn cho nhanh
                    }
                }
                catch (Exception)                       // Nếu lỗi gì đó khi xảy ra, nghĩa là nó đã chết -> Xóa không thương tiếc
                {
                    Globals.ThisAddIn.CustomTaskPanes.RemoveAt(i);
                }
            }*/
        }

        private void ThisAddIn_Shutdown(object sender, System.EventArgs e)
        {
        }
       

        #region VSTO generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InternalStartup()
        {
            this.Startup += new System.EventHandler(ThisAddIn_Startup);
            this.Shutdown += new System.EventHandler(ThisAddIn_Shutdown);
        }
        
        #endregion
    }
}
