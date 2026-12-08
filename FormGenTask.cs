using IDCollectorAddIn.SubForms;
using Microsoft.Office.Interop.Word;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using Word = Microsoft.Office.Interop.Word;
namespace IDCollectorAddIn
{
    /*Class này chứa các chức năng của taskPane "Generate task". Việc kích hoạt taskPane này nằm ở nút "Tạo đề" trên thanh Ribbon-> _fwOnRibb.Createtask */
    public partial class FormGenTask : UserControl
    {
        public List<ContentControl[]> LstProblem { get; set; }
        private FrameworkGenTask _fwGentask = new FrameworkGenTask();
        public Word.Document Doc { get; set; }        
        public FormGenTask(Word.Document _Doc)
        {
            InitializeComponent();        
            Doc = _Doc;            
        }
        
        private void FormGenTask_Load(object sender, EventArgs e)
        {
            _fwGentask.updateView(this);
            Doc.ContentControlBeforeDelete += Doc_ContentControlBeforeDelete;
        }

        private void Doc_ContentControlBeforeDelete(ContentControl OldContentControl, bool InUndoRedo)
        {
            /*LstProblem.FindIndex()*/
        }

        private void button1_Click(object sender, EventArgs e)
        {
            _fwGentask.formatPage(Doc);
            for (int i = 0;i < LstProblem.Count; i++)
            {                
                int st = LstProblem[i][0].Range.End + 1;
                int en = (i == LstProblem.Count - 1) ? Doc.Content.End : LstProblem[i + 1][0].Range.Start - 1;
                Range rgn = Doc.Range(st, en);
                float pagewidth = (Doc.PageSetup.PageWidth - Doc.PageSetup.RightMargin - Doc.PageSetup.LeftMargin - Doc.PageSetup.Gutter);
                
               // _fwGentask.formatProblem(rgn, pagewidth, this.Doc);
                //MessageBox.Show(_fwGentask.getNumtabs(_fwGentask.getRangeOfSubID(rgn),tmpDoc).ToString());
            }
            
        }
    }
}
