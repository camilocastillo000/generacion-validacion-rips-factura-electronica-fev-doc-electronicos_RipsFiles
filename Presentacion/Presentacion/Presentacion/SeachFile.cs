//using System.Data;
//using System.Text;
//using System.Xml;
//using System;
//using System.Collections.Generic;
//using System.IO;
//using ExcelDataReader;
//using Newtonsoft.Json;

using ExcelDataReader;
using Newtonsoft.Json;
using System.Data;
using System.Diagnostics;
using System.Reflection;
using System.Text;

namespace Presentacion
{
    public partial class SeachFile : Form
    {
        public string module { get; private set; }

        public SeachFile(string modulo)
        {
            InitializeComponent();

            module = modulo;
        }

        private void Form1_Load(object sender, EventArgs e)
        {
            if (module == "FacturaElectronicaDeVenta")
            {
                MessageBox.Show("Recuerde ubicar sus Facturas Electronicas XML en la ruta Documentos de su equipo, en una Carpeta con el nombre de su archivo Excel");

            }

        }

        private void button1_Click(object sender, EventArgs e)
        {
            try
            {
                // Agregar el servicio al tipo correspondiente
                switch (module)
                {
                    case "RipsSinFactura":

                        bool statusProcesarArchivoRSF = false;
                        label2.Visible = false;
                        label2.Text = "";

                        using (OpenFileDialog openFileDialog = new OpenFileDialog())
                        {
                            openFileDialog.Filter = "Archivos de texto (*.xlsx)|*.xlsx|Todos los archivos (*.*)|*.*";
                            openFileDialog.Title = "Seleccione un archivo";

                            if (openFileDialog.ShowDialog() == DialogResult.OK)
                            {
                                string rutaArchivo = openFileDialog.FileName;
                                MessageBox.Show($"Archivo seleccionado: {rutaArchivo}", "Información", MessageBoxButtons.OK, MessageBoxIcon.Information);

                                //lógica para leer o procesar el archivo en GestionarArchivoSinXml
                                Logica.GestionarArchivoSinXml geestFile = new Logica.GestionarArchivoSinXml();
                                statusProcesarArchivoRSF = geestFile.ProcesarArchivo(rutaArchivo);

                                if (statusProcesarArchivoRSF == true)
                                {
                                    //mensajes Confirmacion
                                    string mensajeSalida = string.Empty;
                                    string nombreSinExtension = Path.GetFileNameWithoutExtension(rutaArchivo); // Elimina la extensión
                                    string rutaSalidaJson = $@"C:\Users\PC\Documents\{nombreSinExtension}.json";
                                    mensajeSalida = ($"Conversión completada. El archivo JSON se ha guardado como '{rutaSalidaJson}'");
                                    label2.ForeColor = Color.FromArgb(6, 104, 121);
                                    label2.Text = mensajeSalida;
                                    label2.Visible = true;
                                    //Console.WriteLine($"Conversión completada. El archivo JSON se ha guardado como '{rutaSalidaJson}'");
                                    //abrir documentos Folder
                                    string documentosPath = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
                                    Process.Start("explorer.exe", documentosPath + "\\RipsFiles");
                                }
                                else
                                {
                                    //mensajes Status fallido
                                    string mensajeSalida = string.Empty;
                                    mensajeSalida = ($"Conversión Fallida, Verifique la integridad de la estructura de su archivo XLSX");
                                    label2.ForeColor = Color.FromArgb(164, 0, 4);
                                    label2.Text = mensajeSalida;
                                    label2.Visible = true;

                                }
                            }
                            else
                            {
                                MessageBox.Show("Error en el cargue del archivo XLSX");
                            }
                        }

                        break;

                    case "FacturaElectronicaDeVenta":

                        bool statusProcesarArchivoFDV = false;
                        label2.Visible = false;
                        label2.Text = "";

                        using (OpenFileDialog openFileDialog = new OpenFileDialog())
                        {
                            openFileDialog.Filter = "Archivos de texto (*.xlsx)|*.xlsx|Todos los archivos (*.*)|*.*";
                            openFileDialog.Title = "Seleccione un archivo";

                            if (openFileDialog.ShowDialog() == DialogResult.OK)
                            {
                                string rutaArchivo = openFileDialog.FileName;
                                MessageBox.Show($"Archivo seleccionado: {rutaArchivo}", "Información", MessageBoxButtons.OK, MessageBoxIcon.Information);

                                //lógica para leer o procesar el archivo en GestionarArchivoSinXml
                                Logica.GestionarArchivoFacturaElecDeVenta geestFile = new Logica.GestionarArchivoFacturaElecDeVenta();
                                statusProcesarArchivoFDV = geestFile.ProcesarArchivo(rutaArchivo);

                                if (statusProcesarArchivoFDV == true)
                                {
                                    //mensajes Confirmacion
                                    string mensajeSalida = string.Empty;
                                    string nombreSinExtension = Path.GetFileNameWithoutExtension(rutaArchivo); // Elimina la extensión
                                    string rutaSalidaJson = $@"C:\Users\PC\Documents\{nombreSinExtension}.json";
                                    mensajeSalida = ($"Conversión completada. El archivo JSON se ha guardado como '{rutaSalidaJson}'");
                                    label2.ForeColor = Color.FromArgb(6, 104, 121);
                                    label2.Text = mensajeSalida;
                                    label2.Visible = true;
                                    //Console.WriteLine($"Conversión completada. El archivo JSON se ha guardado como '{rutaSalidaJson}'");
                                    //abrir documentos Folder
                                    string documentosPath = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
                                    Process.Start("explorer.exe", documentosPath + "\\RipsFiles");
                                }
                                else
                                {
                                    //mensajes Status fallido
                                    string mensajeSalida = string.Empty;
                                    mensajeSalida = ($"Conversión Fallida, Verifique la integridad de la estructura de su archivo XLSX");
                                    label2.ForeColor = Color.FromArgb(164, 0, 4);
                                    label2.Text = mensajeSalida;
                                    label2.Visible = true;

                                }
                            }
                            else
                            {
                                MessageBox.Show("Error en el cargue del archivo XLSX");
                            }
                        }

                        break;

                        // Otros casos para otros modulos
                }
                
            }//fin try

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());

            }//fin catch     
        }

        private void label2_Click(object sender, EventArgs e)
        {

        }
    }
}