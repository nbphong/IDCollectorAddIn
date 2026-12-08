using System.Collections.Generic;
using System.ComponentModel;
using System.Windows.Forms;
using Word = Microsoft.Office.Interop.Word;
namespace IDCollectorAddIn.SubFrameworks
{
    /// <summary>
    /// Interface gồm dữ liệu, sự kiện và phương thức DÙNG CHUNG trên UI (FormMain/FormXML)
    /// </summary>
    public interface IFormCommon
    {        
        Microsoft.Office.Tools.CustomTaskPane HostTaskPane { get; set; }  // Thuộc tính này để nhận reference của TaskPane       
        List<ComboBox> CboCBD { get; }   // ComboBox C-B-D bắt buộc theo đúng thứ tự: [0: Lớp, 1: Chương, 2: Bài, 3: Dạng, 4: Mức nhận thức, 5: Phân loại]   
        DataGridView DtvProblem { get; }        
        Word.Document Doc { get; }      // Dữ liệu dùng chung
        bool IsDocx { get; }
        string FilterString { get; set; }
        void RefreshData();
        void InitHelper();
    }
    // =========================================================================
    // 2. INTERFACE MỞ RỘNG CHỈ DÀNH CHO FormMain
    // =========================================================================
    public interface IFormVSTO : IFormCommon
    {
        List<Problem> LstProblem { get; }
        BindingList<Problem> GridBinding { get; }
        List<ComboBox> ComboBoxes2 { get; }
        List<RadioButton> RadioButts { get; }
        ComboBox CboRating { get; }
        ComboBox CboNangluc { get; }
        TextBox TBNangluc { get; }

        RichTextBox RtbProblem { get; }
        TabControl TabControl { get; }
        Button Butt_GanID { get; }
        CheckBox ChkBoxFindOpt1 { get; }
        CheckBox ChkBoxFindOpt2 { get; }
        /// <summary>
        /// Phương thức làm mới lại dữ liệu/UI mỗi khi TaskPane được hiển thị lại
        /// </summary>
        
    }
    // =========================================================================
    // 3. INTERFACE MỞ RỘNG CHỈ DÀNH CHO FormXML
    // =========================================================================
    public interface IFormXML : IFormCommon
    {
        OpenedDocManager OpenedDoc { get; set; }
        List<XmlProblem> LstProblem { get; set; }       //Cần thêm set vì ta sẽ gán cả 1 List vào LstProblem. Khác với formVSTO là nó tạo ra sẵn, chỉ có Add thêm phần tử vào
        BindingList<XmlProblem> GridBinding { get; }        
    }
}