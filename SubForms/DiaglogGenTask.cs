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
using static System.Windows.Forms.VisualStyles.VisualStyleElement.Button;
namespace IDCollectorAddIn.SubForms
{
    public partial class DiaglogGenTask : Form
    {               
        public int MyChoice;
        public List<System.Windows.Forms.RadioButton> RadioButts;
        public DiaglogGenTask()
        {
            InitializeComponent();                      
        }
        private void butt_OK_Click(object sender, EventArgs e)
        {                        
            RadioButts = splitContainer1.Panel1.Controls.OfType<System.Windows.Forms.RadioButton>().OrderBy(x => x.Name).ToList();
            MyChoice = RadioButts.FindIndex(p => p.Checked);
            this.DialogResult = DialogResult.OK;
        }

        private void butt_option_Click(object sender, EventArgs e)
        {
            this.DialogResult = DialogResult.Cancel;
        }
        
    }
}
