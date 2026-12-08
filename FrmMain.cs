using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace IDCollectorAddIn
{
    public partial class FrmMain : UserControl
    {
        internal List<TrackedID> problems = new List<TrackedID>();
        private Microsoft.Office.Tools.Word.Document _vstoDoc;
        public Microsoft.Office.Tools.Word.Document vstoDoc
        {
            get { return _vstoDoc; }
            set { _vstoDoc = value; }
        }
        internal FrameworksOnForm _fwOnForm = new FrameworksOnForm();


        public FrmMain()
        {
            InitializeComponent();
            vstoDoc = Globals.Factory.GetVstoObject(Globals.ThisAddIn.Application.ActiveDocument);
            int id = Globals.Ribbons.Ribbon1.drD_Select.SelectedItemIndex;
            this.problems = _fwOnForm.createListID(id, vstoDoc);

        }
    }
}
