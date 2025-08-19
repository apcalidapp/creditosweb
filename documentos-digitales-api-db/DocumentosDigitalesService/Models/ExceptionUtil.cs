using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using System.Web;

namespace DocumentosDigitalesService.Models
{
    public class ExceptionUtil
    {
        static readonly log4net.ILog log = log4net.LogManager.GetLogger(
            System.Reflection.MethodBase.GetCurrentMethod().DeclaringType
        );
        public static void GrabarError(Exception ex, string ASODNI = null)
        {
            string error = ex.Message.Replace("'", "").Replace("\n", "").Replace("\t", "").Replace("\r", "");
            string StackTrace = ex.StackTrace.Trim().Replace("'", "").Replace("\n", "").Replace("\t", "").Replace("\r", "");

            SIO_CONTROL_ERROR sio_control = new SIO_CONTROL_ERROR();
            sio_control.IP_REMOTO = Constantes.GetClientIpAddress();
            Task.Run(() =>
            {
                try
                {
                    DataBase db = new DataBase();
                    sio_control.CODAPLI = Constantes.CODAPLI;
                    sio_control.APLISER = Constantes.NOMBRE_APLICACION;
                    sio_control.DESERR = Constantes.GetValue(error);
                    sio_control.STACKTRACE = Constantes.GetValue(StackTrace);
                    sio_control.HOSTNAME = Constantes.GetHostName();
                    sio_control.IP = Constantes.IP();
                    db.SavaError(sio_control);
                }
                catch (Exception e) { log.Error(e.Message); }
            });
            log.Error(error);
            log.Error(StackTrace);
        }
        public static string ExceptionJson(Exception ex)
        {
            string error = ex.Message.Replace("'", "").Replace("\n", "").Replace("\t", "").Replace("\r", "");
            string StackTrace = ex.StackTrace.Trim().Replace("'", "").Replace("\n", "").Replace("\t", "").Replace("\r", "");
            Mensaje mensaje = new Mensaje();
            mensaje.STACKTRACE = StackTrace;
            mensaje.ICONO = 0;
            mensaje.MENSAJE = Constantes.OCURRIDO_PROBLEMA_SERVIDOR;
            mensaje.APLICACION = Constantes.NOMBRE_APLICACION;
            mensaje.ERROR = error;
            return JsonConvert.SerializeObject(mensaje, Formatting.Indented);
        }
        public static string ExceptionJsonList(Exception ex)
        {
            string error = ex.Message.Replace("'", "").Replace("\n", "").Replace("\t", "").Replace("\r", "");
            string StackTrace = ex.StackTrace.Trim().Replace("'", "").Replace("\n", "").Replace("\t", "").Replace("\r", "");
            List<Mensaje> lista = new List<Mensaje>();
            Mensaje mensaje = new Mensaje();
            mensaje.STACKTRACE = StackTrace;
            mensaje.ICONO = 0;
            mensaje.MENSAJE = Constantes.OCURRIDO_PROBLEMA_SERVIDOR;
            mensaje.APLICACION = Constantes.NOMBRE_APLICACION;
            mensaje.ERROR = error;
            lista.Add(mensaje);
            return JsonConvert.SerializeObject(lista, Formatting.Indented);
        }
    }
}