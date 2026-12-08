using System;
using Word = Microsoft.Office.Interop.Word;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace IDCollectorAddIn
{
    public static class CommonHelper
    {
        public static bool IsDocx(Word.Document doc)   // Kiểm tra xem Document có phải là file .docx hợp lệ không
        {
            if (doc == null) return false;
            try
            {
                // TH1: File đã lưu -> Kiểm tra đuôi file .docx
                string extension = System.IO.Path.GetExtension(doc.Name);
                if (!string.IsNullOrEmpty(extension))
                {
                    return extension.Equals(".docx", StringComparison.OrdinalIgnoreCase);
                }
                // TH2: File mới tạo (doc.Path rỗng, doc.Name dạng "Document1") -> Kiểm tra SaveFormat mặc định của Word xem có phải là DocumentDefault / XMLDocument (.docx) không
                return doc.SaveFormat == (int)Word.WdSaveFormat.wdFormatDocumentDefault || doc.SaveFormat == (int)Word.WdSaveFormat.wdFormatXMLDocument;
            }
            catch
            {
                return false;   // Tránh văng lỗi nếu con trỏ COM đã bị ngắt kết nối
            }
        }
    }
}
