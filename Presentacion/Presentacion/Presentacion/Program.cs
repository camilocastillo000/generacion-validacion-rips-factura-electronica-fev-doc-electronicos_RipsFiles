using Newtonsoft.Json.Linq;

namespace Presentacion
{
    internal static class Program
    {
        /// <summary>
        ///  The main entry point for the application.
        /// </summary>
        /// 


        //[STAThread]
        //static void Main()
        //{
        //    // To customize application configuration such as set high DPI settings or default font,
        //    // see https://aka.ms/applicationconfiguration.
        ////    ApplicationConfiguration.Initialize();
        //    Application.Run(new SeachFile());
        //}

        //VALIDACION LOCAL
        [STAThread]
        static void Main()
        {
            // Configuración inicial de la aplicación Windows Forms
            ApplicationConfiguration.Initialize();

            //// Ejecuta la lógica antes de mostrar la ventana principal
            //if (!Run())
            //{
            //    // Si la validación falla, salir del programa
            //    return;
            //}

            // Inicia la aplicación Windows Forms
            Application.Run(new Index());
        }

        static bool Run()
        {
            DateTime fechaInicial = new DateTime(2025, 1, 1);
            int periodoDiasHabiles = 95;

            DateTime fechaLimite = fechaInicial.AddDays(periodoDiasHabiles);
            DateTime fechaActual;

            try
            {
                // Obtiene la fecha y hora actual del equipo local
                fechaActual = DateTime.Now;

                if (fechaActual > fechaLimite)
                {
                    MessageBox.Show("La fecha límite de prueba ha sido superada.");
                    return false; // No continuar con la aplicación
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error: {ex.Message}");
                return false; // No continuar con la aplicación en caso de error
            }

            return true; // Continuar con la aplicación
        }


        //validacion API
        //[STAThread]
        //static void Main()
        //{
        //    // Configuración inicial de la aplicación Windows Forms
        //    ApplicationConfiguration.Initialize();

        //    //// Ejecuta la lógica asincrónica antes de mostrar la ventana principal
        //    if (!RunAsync().GetAwaiter().GetResult())
        //    {
        //        // Si la validación falla, salir del programa
        //        return;
        //    }

        //    // Inicia la aplicación Windows Forms
        //    Application.Run(new Index());
        //}

        //static async Task<bool> RunAsync()
        //{
        //    DateTime fechaInicial = new DateTime(2025, 1, 1);
        //    int periodoDiasHabiles = 25;

        //    DateTime fechaLimite = fechaInicial.AddDays(periodoDiasHabiles);
        //    DateTime fechaActual;

        //    try
        //    {
        //        using (HttpClient client = new HttpClient())
        //        {
        //            string response = await client.GetStringAsync("http://worldtimeapi.org/api/timezone/America/Bogota");
        //            JObject json = JObject.Parse(response);
        //            fechaActual = DateTime.Parse(json["utc_datetime"].ToString());

        //            if (fechaActual > fechaLimite)
        //            {
        //                MessageBox.Show("La fecha límite de prueba ha sido superada.");
        //                return false; // No continuar con la aplicación
        //            }
        //        }
        //    }
        //    catch (ArgumentNullException ex)
        //    {
        //        MessageBox.Show($"Error: {ex.Message}");
        //        return false; // No continuar con la aplicación en caso de error
        //    }
        //    catch (ArgumentOutOfRangeException ex)
        //    {
        //        MessageBox.Show($"Error: {ex.Message}");
        //        return false; // No continuar con la aplicación en caso de error
        //    }
        //    catch (UriFormatException ex)
        //    {
        //        MessageBox.Show($"Error: {ex.Message}");
        //        return false; // No continuar con la aplicación en caso de error
        //    }
        //    catch (FormatException ex)
        //    {
        //        MessageBox.Show($"Error: {ex.Message}");
        //        return false; // No continuar con la aplicación en caso de error
        //    }
        //    catch (InvalidOperationException ex)
        //    {
        //        MessageBox.Show($"Error: {ex.Message}");
        //        return false; // No continuar con la aplicación en caso de error
        //    }
        //    catch (TaskCanceledException ex)
        //    {
        //        MessageBox.Show($"Error: {ex.Message}");
        //        return false; // No continuar con la aplicación en caso de error
        //    }

        //    catch (HttpRequestException ex)
        //    {
        //        MessageBox.Show($"Error con la conexión a Internet");
        //        return false; // No continuar con la aplicación en caso de error
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show($"Error: {ex.Message}");
        //        return false; // No continuar con la aplicación en caso de error
        //    }

        //    return true; // Continuar con la aplicación
        //}
    }
}