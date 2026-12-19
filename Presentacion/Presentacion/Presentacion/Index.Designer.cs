namespace Presentacion
{
    partial class Index
    {
        /// <summary>
        /// Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        /// Clean up any resources being used.
        /// </summary>
        /// <param name="disposing">true if managed resources should be disposed; otherwise, false.</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Windows Form Designer generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(Index));
            menuStrip1 = new MenuStrip();
            gestionDeRipsToolStripMenuItem = new ToolStripMenuItem();
            cargueXlxsConFacturaXMLToolStripMenuItem = new ToolStripMenuItem();
            cargueExcelToolStripMenuItem = new ToolStripMenuItem();
            gestionDeArchivosToolStripMenuItem = new ToolStripMenuItem();
            gestionDeUsuariosToolStripMenuItem = new ToolStripMenuItem();
            pictureBox1 = new PictureBox();
            menuStrip1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)pictureBox1).BeginInit();
            SuspendLayout();
            // 
            // menuStrip1
            // 
            menuStrip1.Items.AddRange(new ToolStripItem[] { gestionDeRipsToolStripMenuItem, gestionDeArchivosToolStripMenuItem, gestionDeUsuariosToolStripMenuItem });
            menuStrip1.Location = new Point(0, 0);
            menuStrip1.Name = "menuStrip1";
            menuStrip1.Size = new Size(816, 24);
            menuStrip1.TabIndex = 0;
            menuStrip1.Text = "menuStrip1";
            menuStrip1.ItemClicked += menuStrip1_ItemClicked;
            // 
            // gestionDeRipsToolStripMenuItem
            // 
            gestionDeRipsToolStripMenuItem.DropDownItems.AddRange(new ToolStripItem[] { cargueXlxsConFacturaXMLToolStripMenuItem, cargueExcelToolStripMenuItem });
            gestionDeRipsToolStripMenuItem.Name = "gestionDeRipsToolStripMenuItem";
            gestionDeRipsToolStripMenuItem.Size = new Size(100, 20);
            gestionDeRipsToolStripMenuItem.Text = "Gestion de Rips";
            // 
            // cargueXlxsConFacturaXMLToolStripMenuItem
            // 
            cargueXlxsConFacturaXMLToolStripMenuItem.Name = "cargueXlxsConFacturaXMLToolStripMenuItem";
            cargueXlxsConFacturaXMLToolStripMenuItem.Size = new Size(287, 22);
            cargueXlxsConFacturaXMLToolStripMenuItem.Text = "Cargue Xlsx Factura Electrónica de Venta";
            cargueXlxsConFacturaXMLToolStripMenuItem.Click += cargueXlxsConFacturaXMLToolStripMenuItem_Click;
            // 
            // cargueExcelToolStripMenuItem
            // 
            cargueExcelToolStripMenuItem.Name = "cargueExcelToolStripMenuItem";
            cargueExcelToolStripMenuItem.Size = new Size(287, 22);
            cargueExcelToolStripMenuItem.Text = "Cargue Xlsx Rips Sin Factura";
            cargueExcelToolStripMenuItem.Click += cargueExcelToolStripMenuItem_Click;
            // 
            // gestionDeArchivosToolStripMenuItem
            // 
            gestionDeArchivosToolStripMenuItem.Enabled = false;
            gestionDeArchivosToolStripMenuItem.Name = "gestionDeArchivosToolStripMenuItem";
            gestionDeArchivosToolStripMenuItem.Size = new Size(124, 20);
            gestionDeArchivosToolStripMenuItem.Text = "Gestion de Archivos";
            // 
            // gestionDeUsuariosToolStripMenuItem
            // 
            gestionDeUsuariosToolStripMenuItem.Enabled = false;
            gestionDeUsuariosToolStripMenuItem.Name = "gestionDeUsuariosToolStripMenuItem";
            gestionDeUsuariosToolStripMenuItem.Size = new Size(123, 20);
            gestionDeUsuariosToolStripMenuItem.Text = "Gestion de Usuarios";
            // 
            // pictureBox1
            // 
            pictureBox1.BackColor = Color.Transparent;
            pictureBox1.Image = Properties.Resources.icon;
            pictureBox1.Location = new Point(692, 229);
            pictureBox1.Name = "pictureBox1";
            pictureBox1.Size = new Size(112, 113);
            pictureBox1.SizeMode = PictureBoxSizeMode.StretchImage;
            pictureBox1.TabIndex = 1;
            pictureBox1.TabStop = false;
            // 
            // Index
            // 
            AutoScaleDimensions = new SizeF(7F, 15F);
            AutoScaleMode = AutoScaleMode.Font;
            ClientSize = new Size(816, 354);
            Controls.Add(pictureBox1);
            Controls.Add(menuStrip1);
            Icon = (Icon)resources.GetObject("$this.Icon");
            MainMenuStrip = menuStrip1;
            Name = "Index";
            Text = "RIPS";
            Load += Index_Load;
            menuStrip1.ResumeLayout(false);
            menuStrip1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)pictureBox1).EndInit();
            ResumeLayout(false);
            PerformLayout();
        }

        #endregion

        private MenuStrip menuStrip1;
        private ToolStripMenuItem gestionDeRipsToolStripMenuItem;
        private ToolStripMenuItem gestionDeArchivosToolStripMenuItem;
        private ToolStripMenuItem cargueExcelToolStripMenuItem;
        private ToolStripMenuItem gestionDeUsuariosToolStripMenuItem;
        private PictureBox pictureBox1;
        private ToolStripMenuItem cargueXlxsConFacturaXMLToolStripMenuItem;
    }
}