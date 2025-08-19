using DocumentosDigitalesService.Filter;
using DocumentosDigitalesService.Models;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Web.Mvc;

namespace DocumentosDigitalesService.Controllers
{
    [Authorization]
    public class ErrorController : Controller
    {
        // GET: Error
        private DataBase db;

        public ErrorController()
        {
            db = new DataBase();
        }
        [HttpPost]
        public void save(SIO_CONTROL_ERROR obj)
        {
            try
            {
                db.SavaError(obj);
            }
            catch (Exception ex)
            {
                string error = ex.Message.Replace("'", "").Replace("\n", "").Replace("\t", "").Replace("\r", "");
                string StackTrace = ex.StackTrace.Trim().Replace("'", "").Replace("\n", "").Replace("\t", "").Replace("\r", "");
                Mensaje mensaje = new Mensaje();
                mensaje.STACKTRACE = StackTrace;
                mensaje.ICONO = 0;
                mensaje.MENSAJE = Constantes.OCURRIDO_PROBLEMA_SERVIDOR;
                mensaje.APLICACION = Constantes.NOMBRE_APLICACION;
                mensaje.ERROR = error;
            };
        }
    }
}