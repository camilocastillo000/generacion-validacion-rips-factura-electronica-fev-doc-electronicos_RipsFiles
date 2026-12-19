using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Diagnostics;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using static System.Windows.Forms.DataFormats;

namespace Presentacion
{
    public partial class Index : Form
    {
        public Index()
        {
            InitializeComponent();
        }

        private void menuStrip1_ItemClicked(object sender, ToolStripItemClickedEventArgs e)
        {

        }

        private void cargueExcelToolStripMenuItem_Click(object sender, EventArgs e)
        {


            string modulo = "RipsSinFactura";

            SeachFile schFile = new SeachFile(modulo);
            schFile.Show();
        }

        private void Index_Load(object sender, EventArgs e)
        {

        }

        private void cargueXlxsConFacturaXMLToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string modulo = "FacturaElectronicaDeVenta";

            SeachFile schFile = new SeachFile(modulo);
            schFile.Show();
        }
    }
}
