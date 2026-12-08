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
    public partial class TieudeForm : Form
    {
        public TieudeForm()
        {
            InitializeComponent();
            string S = Properties.Settings.Default.pageHeader;
            if (!string.IsNullOrEmpty(S))
            {
                string[] tieude = S.Split(';');
                var ListTB = this.Controls.OfType<System.Windows.Forms.TextBox>().OrderBy(x => x.Name).ToList();
                for(int i = 0; i < Math.Min(tieude.Length, ListTB.Count) ; i++)
                    ListTB[i].Text = tieude[i];
            }
        }
        private void butt_luu_Click(object sender, EventArgs e)
        {
            var ListTB = this.Controls.OfType<System.Windows.Forms.TextBox>().OrderBy(x => x.Name).ToList();
            string S = "";
            foreach (var item in ListTB)
                S += item.Text.Trim() + ";";
            Properties.Settings.Default.pageHeader = S.Substring(0,S.Length-1);
            Properties.Settings.Default.Save();
            this.Close();
        }       
    }
}
