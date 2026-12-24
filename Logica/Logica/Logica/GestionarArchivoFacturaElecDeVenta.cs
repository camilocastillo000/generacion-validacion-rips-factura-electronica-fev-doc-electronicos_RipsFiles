using System.Data;
using System.Text;
using System.Xml;
using System;
using System.Collections.Generic;
using System.IO;
using ExcelDataReader;
using Newtonsoft.Json;
using System.Reflection.Emit;
using OfficeOpenXml;
using Formatting = Newtonsoft.Json.Formatting;
using Newtonsoft.Json.Linq;
using System.Xml.Linq;


namespace Logica
{
    public class GestionarArchivoFacturaElecDeVenta
    {
        public bool ProcesarArchivo(string excelFilePath)
        {
            try
            {
                string nombreSinExtension = Path.GetFileNameWithoutExtension(excelFilePath); // Elimina la extensión

                // Configurar EPPlus para leer el archivo Excel
                ExcelPackage.LicenseContext = LicenseContext.NonCommercial;

                using (var package = new ExcelPackage(new FileInfo(excelFilePath)))
                {
                    // Validar la existencia de las hojas necesarias y su contenido
                    var tranSheet = GetValidWorksheet(package, "TRAN");
                    var usuariosSheet = GetValidWorksheet(package, "USUARIOS");

                    var consultasSheet = GetValidWorksheet(package, "CONSULTAS");
                    var procedimientosSheet = GetValidWorksheet(package, "PROCEDIMIENTOS");
                    var urgenciasSheet = GetValidWorksheet(package, "URGENCIAS");
                    var hospitalizacionSheet = GetValidWorksheet(package, "HOSPITALIZACION");
                    var recienNacidosSheet = GetValidWorksheet(package, "RECIEN_NACIDOS");
                    var medicamentosSheet = GetValidWorksheet(package, "MEDICAMENTOS");
                    var otrosServiciosSheet = GetValidWorksheet(package, "OTROS_SERVICIOS");

                    if (tranSheet == null || usuariosSheet == null || (procedimientosSheet == null && consultasSheet == null && urgenciasSheet == null))
                    {
                        throw new Exception("Las hojas obligatorias no están presentes o no contienen datos.");
                    }
                    // Convertir cada hoja en DataTable
                    var tranTable = ConvertSheetToDataTable(tranSheet);
                    var usuariosTable = ConvertSheetToDataTable(usuariosSheet);

                    var procedimientosTable = procedimientosSheet != null ? ConvertSheetToDataTable(procedimientosSheet) : null;
                    var consultasTable = consultasSheet != null ? ConvertSheetToDataTable(consultasSheet) : null;
                    var urgenciasTable = urgenciasSheet != null ? ConvertSheetToDataTable(urgenciasSheet) : null;
                    var hospitalizacionTable = hospitalizacionSheet != null ? ConvertSheetToDataTable(hospitalizacionSheet) : null;
                    var recienNacidosTable = recienNacidosSheet != null ? ConvertSheetToDataTable(recienNacidosSheet) : null;
                    var medicamentosTable = medicamentosSheet != null ? ConvertSheetToDataTable(medicamentosSheet) : null;
                    var otrosServiciosTable = otrosServiciosSheet != null ? ConvertSheetToDataTable(otrosServiciosSheet) : null;

                    string carpetaGeneral = DefinirCarpeta(nombreSinExtension); // Crear carpeta general con el nombre del archivo Excel

                    // Generar un JSON por cada fila de TRAN
                    foreach (DataRow tranRow in tranTable.Rows)
                    {
                        try
                        {
                            var jsonResult = GenerateJson(tranRow, usuariosTable, procedimientosTable, consultasTable, urgenciasTable, hospitalizacionTable, recienNacidosTable, medicamentosTable, otrosServiciosTable);

                            // Ajustar el JSON
                            string adjustedJson = AdjustJson(jsonResult);
                            //string adjustedJson = jsonResult;

                            string factura = tranRow[1]?.ToString(); // Columna 1 contiene el número de factura
                            string carpetaFactura = Path.Combine(carpetaGeneral, factura); // Crear subcarpeta para la factura
                            if (!Directory.Exists(carpetaFactura))
                            {
                                Directory.CreateDirectory(carpetaFactura); // Crear la subcarpeta
                            }

                            string jsonFileName = Path.Combine(carpetaFactura, $"{factura}.json"); // Ruta del archivo JSON
                            File.WriteAllText(jsonFileName, adjustedJson);

                            //Ordenar cada factura electronica xml en la carpeta que corresponda segun el numero de factura electronica
                            ordenarXMLxJson(carpetaFactura, factura, nombreSinExtension);
                            //limpiar carpeta documentos

                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Error procesando la factura {tranRow[1]}: {ex.Message}");
                            return false;
                        }
                    }
                    limpiarDocumentos(nombreSinExtension);
                    return true;
                }
            }
            catch (Exception)
            {
                throw new Exception("Error procesando el archivo .JSON, Verifique la integridad de la estructura de su archivo XLSX.");
            }
        }

        public void limpiarDocumentos(string nombreSinExtension)
        {
            // Obtener la ruta de la carpeta "Documentos" del usuario
            string carpetaDocumentosUsuario = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
            string rutaCarpeta = Path.Combine(carpetaDocumentosUsuario, nombreSinExtension);

            try
            {
                // Verificar si la carpeta existe antes de intentar eliminarla
                if (Directory.Exists(rutaCarpeta))
                {
                    // Eliminar la carpeta y su contenido
                    Directory.Delete(rutaCarpeta, true);
                    Console.WriteLine($"La carpeta '{rutaCarpeta}' ha sido eliminada correctamente.");
                }
                else
                {
                    Console.WriteLine($"No se encontró la carpeta '{rutaCarpeta}'.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error al eliminar la carpeta '{rutaCarpeta}': {ex.Message}");
            }
        }

        private void ordenarXMLxJson(string carpetaFactura, string factura, string nombreSinExtension)
        {
            // Obtener la ruta de la carpeta "Documentos" del usuario
            string carpetaDocumentosUsuario = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), nombreSinExtension);
            //string carpetaDestino = Path.Combine(carpetaFactura, factura);
            string carpetaDestino = Path.Combine(carpetaFactura);

            // Verificar si la carpeta de documentos existe
            if (!Directory.Exists(carpetaDocumentosUsuario))
            {
                Console.WriteLine($"La carpeta {carpetaDocumentosUsuario} no existe.");
                return;
            }

            //// Crear la carpeta de destino si no existe
            //if (!Directory.Exists(carpetaDestino))
            //{
            //    Directory.CreateDirectory(carpetaDestino);
            //}

            // Obtener todos los archivos XML dentro de la carpeta
            var archivosXml = Directory.GetFiles(carpetaDocumentosUsuario, "*.xml");

            foreach (var archivo in archivosXml)
            {
                try
                {
                    // Cargar el archivo XML
                    XDocument xmlDoc = XDocument.Load(archivo);

                    // Buscar el elemento <cbc:ParentDocumentID> dentro del XML
                    var parentDocumentId = xmlDoc.Descendants().FirstOrDefault(e => e.Name.LocalName == "ParentDocumentID")?.Value;

                    if (parentDocumentId != null)
                    {
                        // Comparar el valor del XML con la factura, ignorando guiones y diferencias menores
                        string facturaNormalizada = factura.Replace("-", "").ToLower();
                        string parentDocumentIdNormalizado = parentDocumentId.Replace("-", "").ToLower();

                        if (parentDocumentIdNormalizado.Contains(facturaNormalizada))
                        {
                            // Mover el archivo XML a la nueva carpeta
                            string nombreArchivo = Path.GetFileName(archivo);
                            string destino = Path.Combine(carpetaDestino, nombreArchivo);
                            File.Move(archivo, destino);

                            Console.WriteLine($"Archivo {nombreArchivo} movido a {carpetaDestino}");
                        }
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error procesando {archivo}: {ex.Message}");
                }
            }
        }

        private static string DefinirCarpeta(string nombreCliente)
        {
            string documentosPath = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
            string carpetaGeneral = Path.Combine(documentosPath, "RipsFiles", nombreCliente);

            try
            {
                if (!Directory.Exists(carpetaGeneral))
                {
                    Directory.CreateDirectory(carpetaGeneral); // Crear carpeta general
                }
                return carpetaGeneral;
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error al crear la carpeta general: " + ex.Message);
                return "false";
            }
        }

        private static ExcelWorksheet GetValidWorksheet(ExcelPackage package, string sheetName)
        {
            var sheet = package.Workbook.Worksheets[sheetName];
            if (sheet != null && sheet.Dimension != null && sheet.Dimension.Rows > 1) // Verifica que la hoja no esté vacía
            {
                return sheet;
            }
            return null; // Devuelve null si la hoja no existe o está vacía
        }

        private static DataTable ConvertSheetToDataTable(ExcelWorksheet worksheet)
        {
            DataTable table = new DataTable();
            foreach (var firstRowCell in worksheet.Cells[1, 1, 1, worksheet.Dimension.End.Column])
            {
                table.Columns.Add(firstRowCell.Text);
            }

            for (int rowNum = 2; rowNum <= worksheet.Dimension.End.Row; rowNum++)
            {
                var wsRow = worksheet.Cells[rowNum, 1, rowNum, worksheet.Dimension.End.Column];
                DataRow row = table.NewRow();
                foreach (var cell in wsRow)
                {
                    row[cell.Start.Column - 1] = cell.Text;
                }
                table.Rows.Add(row);
            }
            return table;
        }

        private static string GenerateJson(DataRow tranRow, DataTable usuarios, DataTable procedimientosTable, DataTable consultasTable, DataTable urgenciasTable,
            DataTable hospitalizacionTable, DataTable recienNacidosTable, DataTable medicamentosSheet, DataTable otrosServiciosTable)
        {
            string factura = tranRow[1]?.ToString(); // Columna 1: Número de factura
            var usuariosList = new List<object>();

            // Agrupar los servicios por usuario
            var serviciosPorUsuario = new Dictionary<string, Dictionary<string, List<object>>>();

            // Procesar consultas
            ProcesarServicios("consultas", consultasTable, usuarios, factura, serviciosPorUsuario);

            // Procesar procedimientos
            ProcesarServicios("procedimientos", procedimientosTable, usuarios, factura, serviciosPorUsuario);

            // Procesar urgencias
            ProcesarServicios("urgencias", urgenciasTable, usuarios, factura, serviciosPorUsuario);

            // Procesar urgencias
            ProcesarServicios("hospitalizacion", hospitalizacionTable, usuarios, factura, serviciosPorUsuario);

            // Procesar urgencias
            ProcesarServicios("recienNacidos", recienNacidosTable, usuarios, factura, serviciosPorUsuario);

            // Procesar urgencias
            ProcesarServicios("medicamentos", medicamentosSheet, usuarios, factura, serviciosPorUsuario);

            // Procesar urgencias
            ProcesarServicios("otrosServicios", otrosServiciosTable, usuarios, factura, serviciosPorUsuario);

            // Construir la lista de usuarios con sus servicios
            foreach (var usuarioServicios in serviciosPorUsuario)
            {
                //string ccUsuario = usuarioServicios.Key;
                string ccUsuario = usuarioServicios.Key;
                var servicios = usuarioServicios.Value;

                var usuarioRow = usuarios.AsEnumerable().FirstOrDefault(row => row[1]?.ToString() == ccUsuario);

                if (usuarioRow == null)
                {
                    throw new Exception($"No se encontró un usuario con documento: {ccUsuario}, en la factura: {factura}");
                }

                var usuarioJson = new
                {
                    tipoDocumentoIdentificacion = usuarioRow[0] == DBNull.Value ||
                    string.IsNullOrWhiteSpace(usuarioRow[0]?.ToString()) ? null : usuarioRow[0].ToString(),
                    numDocumentoIdentificacion = usuarioRow[1] == DBNull.Value ||
                    string.IsNullOrWhiteSpace(usuarioRow[1]?.ToString()) ? null : usuarioRow[1].ToString(),
                    tipoUsuario = usuarioRow[2] == DBNull.Value ||
                    string.IsNullOrWhiteSpace(usuarioRow[2]?.ToString()) ? null : usuarioRow[2].ToString(),
                    fechaNacimiento = FormatearFechaNC(usuarioRow[3]?.ToString()),
                    codSexo = usuarioRow[4] == DBNull.Value ||
                    string.IsNullOrWhiteSpace(usuarioRow[4]?.ToString()) ? null : usuarioRow[4].ToString(),
                    codPaisResidencia = usuarioRow[5] == DBNull.Value ||
                    string.IsNullOrWhiteSpace(usuarioRow[5]?.ToString()) ? null : usuarioRow[5].ToString(),
                    codPaisOrigen = usuarioRow[6] == DBNull.Value ||
                    string.IsNullOrWhiteSpace(usuarioRow[6]?.ToString()) ? null : usuarioRow[6].ToString(),
                    codMunicipioResidencia = usuarioRow[7] == DBNull.Value ||
                    string.IsNullOrWhiteSpace(usuarioRow[7]?.ToString()) ? null : usuarioRow[7].ToString(),
                    codZonaTerritorialResidencia = usuarioRow[8] == DBNull.Value ||
                    string.IsNullOrWhiteSpace(usuarioRow[8]?.ToString()) ? null : usuarioRow[8].ToString(),
                    incapacidad = usuarioRow[9] == DBNull.Value ||
                    string.IsNullOrWhiteSpace(usuarioRow[9]?.ToString()) ? null : usuarioRow[9].ToString(),
                    consecutivo = int.TryParse(usuarioRow[10]?.ToString(), out int consecutivoValue) ? consecutivoValue : 0,
                    servicios = servicios
                };

                usuariosList.Add(usuarioJson);
            }

            var mainJson = new
            {
                numDocumentoIdObligado = tranRow[0]?.ToString(), // Columna 0: NIT
                numFactura = factura,
                tipoNota = tranRow[2] == DBNull.Value ||
                string.IsNullOrWhiteSpace(tranRow[2]?.ToString()) ? null : tranRow[2].ToString(), // Columna 2: Tipo Nota
                numNota = tranRow[3] == DBNull.Value ||
                string.IsNullOrWhiteSpace(tranRow[3]?.ToString()) ? null : tranRow[3].ToString(), // Columna 3: Número de Nota
                usuarios = usuariosList
            };

            return JsonConvert.SerializeObject(mainJson, Formatting.Indented);
        }

        public static string AdjustJson(string originalJson)
        {
            try
            {
                // Parsear el JSON original
                var jsonObject = JObject.Parse(originalJson);

                ////////////// Actualizar los valores del nivel superior

                //el numero de factura informado en rips debe ser igual al informado en la fac electronica de venta -- Resolución No. 1036 de 2022
                //cuando es RIPS con factura electronica de venta, tiene que coincidir el num de fac, si es sin factura electronica de venta, el num de fac es null

                /*
                 * Si los RIPS no corresponden a
                    nota crédito, nota débito o nota
                    ajuste RIPS, no se debe
                    informar el tipo de nota.
                    Valores permitidos NA, NC, ND
                    o null según:
                    NC: Nota crédito
                    ND: Nota débito
                    NA: Nota ajuste
                    null: ningún tipo de nota

                    Resolución No. 1036 de 2022
                 */
                if ((string?)jsonObject["tipoNota"] == "NA")
                {
                    jsonObject["tipoNota"] = "NA";
                }
                else if ((string?)jsonObject["tipoNota"] == "NC")
                {
                    jsonObject["tipoNota"] = "NC";
                }
                else if ((string?)jsonObject["tipoNota"] == "ND")
                {
                    jsonObject["tipoNota"] = "ND";
                }
                else
                {
                    jsonObject["tipoNota"] = "null";
                }

                // Recorrer la lista de usuarios
                var usuarios = jsonObject["usuarios"] as JArray;
                if (usuarios != null)
                {
                    foreach (var usuario in usuarios)
                    {
                        // Recorrer los servicios del usuario
                        var servicios = usuario["servicios"] as JObject;
                        if (servicios != null)
                        {
                            foreach (var servicio in servicios.Properties())
                            {
                                var serviciosArray = servicio.Value as JArray;
                                if (serviciosArray != null)
                                {
                                    foreach (var servicioItem in serviciosArray)
                                    {
                                        // Ajustar valores específicos según las indicaciones
                                        servicioItem["numFEVPagoModerador"] = "null";

                                        // Retirar comillas dobles para los valores indicados
                                        ConvertToInt(servicioItem, "codServicio");
                                        ConvertToInt(servicioItem, "consecutivo");
                                        ConvertToInt(servicioItem, "vrServicio");
                                        ConvertToInt(servicioItem, "valorPagoModerador");

                                        ConvertToNullIfEmpty(servicioItem, "codDiagnosticoRelacionado1");
                                        ConvertToNullIfEmpty(servicioItem, "codDiagnosticoRelacionado2");
                                        ConvertToNullIfEmpty(servicioItem, "codDiagnosticoRelacionado3");
                                        ConvertToNullIfEmpty(servicioItem, "codDiagnosticoRelacionado");
                                        ConvertToNullIfEmpty(servicioItem, "codComplicacion");

                                        // Nueva validación para idMIPRES y valores similares
                                        ConvertToNullIfStringNull(servicioItem, "idMIPRES");
                                    }
                                }
                            }
                        }
                    }
                }

                // Serializar nuevamente el JSON ajustado
                return JsonConvert.SerializeObject(jsonObject, Formatting.Indented);
            }
            catch (Exception ex)
            {
                throw new Exception($"Error ajustando el JSON: {ex.Message}");
            }
        }

        private static void ConvertToNullIfStringNull(JToken token, string propertyName)
        {
            if (token[propertyName] != null && token[propertyName]?.ToString() == "null")
            {
                token[propertyName] = null;
            }
        }

        private static void ConvertToInt(JToken token, string propertyName)
        {
            if (token[propertyName] != null && int.TryParse(token[propertyName]?.ToString(), out int intValue))
            {
                token[propertyName] = intValue;
            }
        }

        private static void ConvertToNullIfEmpty(JToken token, string propertyName)
        {
            if (token[propertyName] != null && string.IsNullOrWhiteSpace(token[propertyName]?.ToString()))
            {
                token[propertyName] = null;
            }
        }


        private static readonly Dictionary<string, Dictionary<string, int>> ConfiguracionServicios = new()
        {
            { "consultas", new Dictionary<string, int>
                {
                    { "columnaFactura", 19 },
                    { "columnaDocumento", 21 }
                }
            },
            { "procedimientos", new Dictionary<string, int>
                {
                    { "columnaFactura", 18 },
                    { "columnaDocumento", 20 }
                }
            },
            { "urgencias", new Dictionary<string, int>
                {
                    { "columnaFactura", 9 },
                    { "columnaDocumento", -1 } // No aplica para este servicio
                }
            },
            // Agregar la configuración para los demás servicios...
        };

        private static void ProcesarServicios(
            string nombreServicio,
            DataTable serviciosTable,
            DataTable usuarios,
            string factura,
            Dictionary<string, Dictionary<string, List<object>>> serviciosPorUsuario)
        {
            // Validar si la tabla de servicios es nula o no tiene filas
            if (serviciosTable == null || serviciosTable.Rows.Count == 0)
            {
                Console.WriteLine($"La hoja {nombreServicio} está vacía o no existe.");
                return;
            }

            // Obtener la configuración específica del servicio
            if (!ConfiguracionServicios.TryGetValue(nombreServicio, out var configuracion))
            {
                throw new Exception($"No existe configuración para el servicio: {nombreServicio}");
            }

            int columnaFactura = configuracion["columnaFactura"];
            int columnaDocumento = configuracion["columnaDocumento"];

            // Iterar sobre cada fila del DataTable servicios
            foreach (DataRow servicioRow in serviciosTable.Rows)
            {
                // Validar factura
                if (columnaFactura >= 0 && servicioRow[columnaFactura]?.ToString() != factura)
                {
                    continue;
                }

                // Obtener el documento del usuario si aplica
                string ccServicio = columnaDocumento >= 0 ? servicioRow[columnaDocumento]?.ToString() : null;

                // Inicializar las estructuras si no existen
                if (!string.IsNullOrEmpty(ccServicio) && !serviciosPorUsuario.ContainsKey(ccServicio))
                {
                    serviciosPorUsuario[ccServicio] = new Dictionary<string, List<object>>();
                }

                if (!string.IsNullOrEmpty(ccServicio) && !serviciosPorUsuario[ccServicio].ContainsKey(nombreServicio))
                {
                    serviciosPorUsuario[ccServicio][nombreServicio] = new List<object>();
                }

                // Agregar el servicio al tipo correspondiente
                switch (nombreServicio)
                {
                    case "consultas":
                        serviciosPorUsuario[ccServicio][nombreServicio].Add(new
                        {
                            codPrestador = servicioRow[0] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[0]?.ToString()) ? null : servicioRow[0].ToString(),
                            fechaInicioAtencion = FormatearFecha(servicioRow[1]?.ToString()),
                            numAutorizacion = servicioRow[2] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[2]?.ToString()) ? null : servicioRow[2].ToString(),
                            codConsulta = servicioRow[3] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[3]?.ToString()) ? null : servicioRow[3].ToString(),
                            modalidadGrupoServicioTecSal = servicioRow[4] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[4]?.ToString()) ? null : servicioRow[4].ToString(),
                            grupoServicios = servicioRow[5] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[5]?.ToString()) ? null : servicioRow[5].ToString(),
                            codServicio = int.TryParse(servicioRow[6]?.ToString(), out int codServicioCON) ? codServicioCON : 0,
                            finalidadTecnologiaSalud = servicioRow[7] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[7]?.ToString()) ? null : servicioRow[7].ToString(),
                            causaMotivoAtencion = servicioRow[8] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[8]?.ToString()) ? null : servicioRow[8].ToString(),
                            codDiagnosticoPrincipal = servicioRow[9] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[9]?.ToString()) ? null : servicioRow[9].ToString(),
                            codDiagnosticoRelacionado1 = servicioRow[10] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[10]?.ToString()) ? null : servicioRow[10].ToString(),
                            codDiagnosticoRelacionado2 = servicioRow[11] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[11]?.ToString()) ? null : servicioRow[11].ToString(),
                            codDiagnosticoRelacionado3 = servicioRow[12] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[12]?.ToString()) ? null : servicioRow[12].ToString(),
                            tipoDiagnosticoPrincipal = servicioRow[13] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[13]?.ToString()) ? null : servicioRow[13].ToString(),
                            tipoDocumentoIdentificacion = servicioRow[14] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[14]?.ToString()) ? null : servicioRow[14].ToString(),
                            numDocumentoIdentificacion = servicioRow[15] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[15]?.ToString()) ? null : servicioRow[15].ToString(),
                            vrServicio = int.TryParse(servicioRow[16]?.ToString(), out int vrServicioCON) ? vrServicioCON : 0,
                            conceptoRecaudo = servicioRow[17] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[17]?.ToString()) ? null : servicioRow[17].ToString(),
                            valorPagoModerador = int.TryParse(servicioRow[16]?.ToString(), out int valorPagoModeradorCON) ? valorPagoModeradorCON : 0,
                            numFEVPagoModerador = servicioRow[19] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[19]?.ToString()) ? null : servicioRow[19].ToString(),
                            consecutivo = int.TryParse(servicioRow[20]?.ToString(), out int concon) ? concon : 0
                        });
                        break;

                    case "procedimientos":
                        serviciosPorUsuario[ccServicio][nombreServicio].Add(new
                        {
                            codPrestador = servicioRow[0] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[0]?.ToString()) ? null : servicioRow[0].ToString(),
                            fechaInicioAtencion = FormatearFecha(servicioRow[1]?.ToString()),
                            idMIPRES = servicioRow[2] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[2]?.ToString()) ? null : servicioRow[2].ToString(),
                            numAutorizacion = servicioRow[3] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[3]?.ToString()) ? null : servicioRow[3].ToString(),
                            codProcedimiento = servicioRow[4] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[4]?.ToString()) ? null : servicioRow[4].ToString(),
                            viaIngresoServicioSalud = servicioRow[5] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[5]?.ToString()) ? null : servicioRow[5].ToString(),
                            modalidadGrupoServicioTecSal = servicioRow[6] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[6]?.ToString()) ? null : servicioRow[6].ToString(),
                            grupoServicios = servicioRow[7] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[7]?.ToString()) ? null : servicioRow[7].ToString(),
                            codServicio = int.TryParse(servicioRow[8]?.ToString(), out int codServicioPR) ? codServicioPR : 0,
                            finalidadTecnologiaSalud = servicioRow[9] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[9]?.ToString()) ? null : servicioRow[9].ToString(),
                            tipoDocumentoIdentificacion = servicioRow[10] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[10]?.ToString()) ? null : servicioRow[10].ToString(),
                            numDocumentoIdentificacion = servicioRow[11] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[11]?.ToString()) ? null : servicioRow[11].ToString(),
                            codDiagnosticoPrincipal = servicioRow[12] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[12]?.ToString()) ? null : servicioRow[12].ToString(),
                            codDiagnosticoRelacionado = servicioRow[13] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[13]?.ToString()) ? null : servicioRow[13].ToString(),
                            codComplicacion = servicioRow[14] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[14]?.ToString()) ? null : servicioRow[14].ToString(),
                            vrServicio = int.TryParse(servicioRow[15]?.ToString(), out int vrServicioPR) ? vrServicioPR : 0,
                            conceptoRecaudo = servicioRow[16] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[16]?.ToString()) ? null : servicioRow[16].ToString(),
                            valorPagoModerador = int.TryParse(servicioRow[17]?.ToString(), out int valorPagoModeradorPR) ? valorPagoModeradorPR : 0,
                            numFEVPagoModerador = servicioRow[18] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[18]?.ToString()) ? null : servicioRow[18].ToString(),
                            consecutivo = int.TryParse(servicioRow[19]?.ToString(), out int conpro) ? conpro : 0
                        });
                        break;

                    case "urgencias":
                        serviciosPorUsuario[ccServicio][nombreServicio].Add(new
                        {
                            codPrestador = servicioRow[0] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[0]?.ToString()) ? null : servicioRow[0].ToString(),
                            fechaInicioAtencion = FormatearFecha(servicioRow[1]?.ToString()),
                            causaMotivoAtencion = servicioRow[2] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[2]?.ToString()) ? null : servicioRow[2].ToString(),
                            codDiagnosticoPrincipal = servicioRow[3] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[3]?.ToString()) ? null : servicioRow[3].ToString(),
                            codDiagnosticoRelacionadoE1 = servicioRow[4] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[4]?.ToString()) ? null : servicioRow[4].ToString(),
                            codDiagnosticoRelacionadoE2 = servicioRow[5] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[5]?.ToString()) ? null : servicioRow[5].ToString(),
                            codDiagnosticoRelacionadoE3 = servicioRow[6] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[6]?.ToString()) ? null : servicioRow[6].ToString(),
                            condicionDestino = servicioRow[7] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[7]?.ToString()) ? null : servicioRow[7].ToString(),
                            codDiagnosticoCausaMuerte = servicioRow[8] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[8]?.ToString()) ? null : servicioRow[8].ToString(),
                            fechaEgreso = FormatearFecha(servicioRow[9]?.ToString()),
                            consecutivo = int.TryParse(servicioRow[10]?.ToString(), out int conurg) ? conurg : 0
                        });
                        break;

                    case "hospitalizacion":
                        serviciosPorUsuario[ccServicio][nombreServicio].Add(new
                        {
                            codPrestador = servicioRow[0] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[0]?.ToString()) ? null : servicioRow[0].ToString(),
                            viaIngresoServicioSalud = servicioRow[1] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[1]?.ToString()) ? null : servicioRow[1].ToString(),
                            fechaInicioAtencion = FormatearFecha(servicioRow[2]?.ToString()),
                            numAutorizacion = servicioRow[3] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[3]?.ToString()) ? null : servicioRow[3].ToString(),
                            causaMotivoAtencion = servicioRow[4] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[4]?.ToString()) ? null : servicioRow[4].ToString(),
                            codDiagnosticoPrincipal = servicioRow[5] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[5]?.ToString()) ? null : servicioRow[5].ToString(),
                            codDiagnosticoRelacionadoE1 = servicioRow[6] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[6]?.ToString()) ? null : servicioRow[6].ToString(),
                            codDiagnosticoRelacionadoE2 = servicioRow[7] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[7]?.ToString()) ? null : servicioRow[7].ToString(),
                            codDiagnosticoRelacionadoE3 = servicioRow[8] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[8]?.ToString()) ? null : servicioRow[8].ToString(),
                            codComplicacion = servicioRow[9] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[9]?.ToString()) ? null : servicioRow[9].ToString(),
                            condicionDestinoUsuarioEgreso = servicioRow[10] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[10]?.ToString()) ? null : servicioRow[10].ToString(),
                            codDiagnosticoCausaMuerte = servicioRow[11] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[11]?.ToString()) ? null : servicioRow[11].ToString(),
                            fechaEgreso = FormatearFecha(servicioRow[12]?.ToString()),
                            consecutivo = int.TryParse(servicioRow[13]?.ToString(), out int conhos) ? conhos : 0
                        });
                        break;

                    case "recienNacidos":
                        serviciosPorUsuario[ccServicio][nombreServicio].Add(new
                        {
                            codPrestador = servicioRow[0] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[0]?.ToString()) ? null : servicioRow[0].ToString(),
                            tipoDocumentoIdentificacion = servicioRow[1] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[1]?.ToString()) ? null : servicioRow[1].ToString(),
                            numDocumentoIdentificacion = servicioRow[2] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[2]?.ToString()) ? null : servicioRow[2].ToString(),
                            fechaNacimiento = FormatearFecha(servicioRow[3]?.ToString()),
                            edadGestacional = servicioRow[4] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[4]?.ToString()) ? null : servicioRow[4].ToString(),
                            numConsultasPrenatal = servicioRow[5] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[5]?.ToString()) ? null : servicioRow[5].ToString(),
                            codSexoBiologico = servicioRow[6] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[6]?.ToString()) ? null : servicioRow[6].ToString(),
                            peso = servicioRow[7] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[7]?.ToString()) ? null : servicioRow[7].ToString(),
                            codDiagnosticoPrincipal = servicioRow[8] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[8]?.ToString()) ? null : servicioRow[8].ToString(),
                            condicionDestino = servicioRow[9] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[9]?.ToString()) ? null : servicioRow[9].ToString(),
                            codDiagnosticoCausaMuerte = servicioRow[10] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[10]?.ToString()) ? null : servicioRow[10].ToString(),
                            fechaEgreso = FormatearFecha(servicioRow[11]?.ToString()),
                            consecutivo = int.TryParse(servicioRow[12]?.ToString(), out int conrn) ? conrn : 0
                        });
                        break;

                    case "medicamentos":
                        serviciosPorUsuario[ccServicio][nombreServicio].Add(new
                        {
                            codPrestador = servicioRow[0] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[0]?.ToString()) ? null : servicioRow[0].ToString(),
                            numAutorizacion = servicioRow[1] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[1]?.ToString()) ? null : servicioRow[1].ToString(),
                            idMIPRES = servicioRow[2] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[2]?.ToString()) ? null : servicioRow[2].ToString(),
                            fechaDispensAmon = FormatearFecha(servicioRow[3]?.ToString()),
                            codDiagnosticoPrincipal = servicioRow[4] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[4]?.ToString()) ? null : servicioRow[4].ToString(),
                            codDiagnosticoRelacionado = servicioRow[5] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[5]?.ToString()) ? null : servicioRow[5].ToString(),
                            tipoMedicamento = servicioRow[6] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[6]?.ToString()) ? null : servicioRow[6].ToString(),
                            codTecnologiaSalud = servicioRow[7] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[7]?.ToString()) ? null : servicioRow[7].ToString(),
                            nomTecnologiaSalud = servicioRow[8] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[8]?.ToString()) ? null : servicioRow[8].ToString(),
                            unidadMedida = servicioRow[9] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[9]?.ToString()) ? null : servicioRow[9].ToString(),
                            formaFarmaceutica = servicioRow[10] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[10]?.ToString()) ? null : servicioRow[10].ToString(),
                            unidadMinDispensa = servicioRow[11] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[11]?.ToString()) ? null : servicioRow[11].ToString(),
                            cantidadMedicamento = servicioRow[12] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[12]?.ToString()) ? null : servicioRow[12].ToString(),
                            diasTratamiento = servicioRow[13] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[13]?.ToString()) ? null : servicioRow[13].ToString(),
                            tipoDocumentoIdentificacion = servicioRow[14] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[14]?.ToString()) ? null : servicioRow[14].ToString(),
                            numDocumentoIdentificacion = servicioRow[15] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[15]?.ToString()) ? null : servicioRow[15].ToString(),
                            vrUnitMedicamento = servicioRow[16] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[16]?.ToString()) ? null : servicioRow[16].ToString(),
                            vrServicio = int.TryParse(servicioRow[17]?.ToString(), out int vrServicioMD) ? vrServicioMD : 0,
                            conceptoRecaudo = servicioRow[18] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[18]?.ToString()) ? null : servicioRow[18].ToString(),
                            valorPagoModerador = int.TryParse(servicioRow[19]?.ToString(), out int valorPagoModeradorMD) ? valorPagoModeradorMD : 0,
                            numFEVPagoModerador = servicioRow[20] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[20]?.ToString()) ? null : servicioRow[20].ToString(),
                            consecutivo = int.TryParse(servicioRow[21]?.ToString(), out int conmed) ? conmed : 0
                        });
                        break;

                    case "otrosServicios":
                        serviciosPorUsuario[ccServicio][nombreServicio].Add(new
                        {
                            codPrestador = servicioRow[0] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[0]?.ToString()) ? null : servicioRow[0].ToString(),
                            numAutorizacion = servicioRow[1] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[1]?.ToString()) ? null : servicioRow[1].ToString(),
                            idMIPRES = servicioRow[2] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[2]?.ToString()) ? null : servicioRow[2].ToString(),
                            fechaSuministroTecnologia = FormatearFecha(servicioRow[3]?.ToString()),
                            tipoOS = servicioRow[4] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[4]?.ToString()) ? null : servicioRow[4].ToString(),
                            codTecnologiaSalud = servicioRow[5] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[5]?.ToString()) ? null : servicioRow[5].ToString(),
                            nomTecnologiaSalud = servicioRow[6] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[6]?.ToString()) ? null : servicioRow[6].ToString(),
                            cantidadOS = servicioRow[7] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[7]?.ToString()) ? null : servicioRow[7].ToString(),
                            tipoDocumentoIdentificacion = servicioRow[8] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[8]?.ToString()) ? null : servicioRow[8].ToString(),
                            numDocumentoIdentificacion = servicioRow[9] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[9]?.ToString()) ? null : servicioRow[9].ToString(),
                            vrUnitOS = servicioRow[10] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[10]?.ToString()) ? null : servicioRow[10].ToString(),
                            vrServicio = int.TryParse(servicioRow[11]?.ToString(), out int vrServicioots) ? vrServicioots : 0,
                            conceptoRecaudo = servicioRow[12] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[12]?.ToString()) ? null : servicioRow[12].ToString(),
                            valorPagoModerador = int.TryParse(servicioRow[13]?.ToString(), out int valorPagoModeradorots) ? valorPagoModeradorots : 0,
                            numFEVPagoModerador = servicioRow[14] == DBNull.Value ||
                            string.IsNullOrWhiteSpace(servicioRow[14]?.ToString()) ? null : servicioRow[14].ToString(),
                            consecutivo = int.TryParse(servicioRow[15]?.ToString(), out int conots) ? conots : 0
                        });
                        break;
                        // Otros casos para otros servicios
                }
            }
        }

        private static string FormatearFecha(string fechaOriginal)
        {

            //if (string.IsNullOrWhiteSpace(fechaOriginal)) return null;

            //// Reemplazar "/" por "-"
            //string fechaConGuiones = fechaOriginal.Replace("/", "-");
            //string fechaSimple = fechaConGuiones.Replace("am", "").Replace("pm", "").Trim();

            //// Comprobar si contiene hora, si no, añadir "00:00"
            //if (!fechaSimple.Contains(":"))
            //{
            //    fechaSimple += " 00:00";
            //}

            //return fechaSimple;

            string fechaPrevia = string.Empty;
            string fechaFinal = string.Empty;

            if (string.IsNullOrWhiteSpace(fechaOriginal)) return null;

            // Intentar convertir la fecha usando DateTime
            if (DateTime.TryParse(fechaOriginal.Replace("am", "").Replace("pm", "").Trim(), out DateTime fecha))
            {
                // Verificar si la fecha no tiene hora (hora por defecto es 00:00)
                if (fecha.TimeOfDay == TimeSpan.Zero)
                {
                    fecha = fecha.Date; // Asegurar que la hora sea 00:00
                }
                fechaPrevia = fecha.ToString("yyyy-MM-dd HH:mm");
                fechaFinal = fechaPrevia.Replace("/", "-");
                return fechaFinal; // Formato deseado
            }

            // Si no se puede convertir, devolver la fecha original
            fechaPrevia = fechaOriginal.ToString();
            fechaFinal = fechaPrevia.Replace("/", "-");
            return fechaFinal;
        }
        private static string FormatearFechaNC(string fechaOriginal)
        {

            //if (string.IsNullOrWhiteSpace(fechaOriginal)) return null;

            //// Reemplazar "/" por "-"
            //string fechaConGuiones = fechaOriginal.Replace("/", "-");
            //string fechaSimple = fechaConGuiones.Replace("am", "").Replace("pm", "").Trim();

            //// Comprobar si contiene hora, si no, añadir "00:00"
            //if (!fechaSimple.Contains(":"))
            //{
            //    fechaSimple += " 00:00";
            //}

            //return fechaSimple;

            string fechaPrevia = string.Empty;
            string fechaFinal = string.Empty;

            if (string.IsNullOrWhiteSpace(fechaOriginal)) return null;

            // Intentar convertir la fecha usando DateTime
            if (DateTime.TryParse(fechaOriginal.Replace("am", "").Replace("pm", "").Trim(), out DateTime fecha))
            {
                //// Verificar si la fecha no tiene hora (hora por defecto es 00:00)
                //if (fecha.TimeOfDay == TimeSpan.Zero)
                //{
                //    fecha = fecha.Date; // Asegurar que la hora sea 00:00
                //}
                fechaPrevia = fecha.ToString("yyyy-MM-dd");
                fechaFinal = fechaPrevia.Replace("/", "-");
                return fechaFinal; // Formato deseado
            }

            // Si no se puede convertir, devolver la fecha original
            fechaPrevia = fechaOriginal.ToString();
            fechaFinal = fechaPrevia.Replace("/", "-");
            return fechaFinal;
        }
    }
}
