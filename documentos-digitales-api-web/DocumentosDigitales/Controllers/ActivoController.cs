using DocumentosDigitales.Models;
using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using System.Web;
using System.Web.Mvc;

namespace DocumentosDigitales.Controllers
{
    public class ActivoController : Controller
    {
        readonly log4net.ILog log = log4net.LogManager.GetLogger(
           System.Reflection.MethodBase.GetCurrentMethod().DeclaringType
       );

        // GET: Activo
        [HttpGet]
        public string Index()
        {
            Task.Run(() =>
            {
                log.Info(JsonConvert.SerializeObject("ACTIVO", Formatting.Indented));
            });

            MensajeActivo mensaje = new MensajeActivo();
            mensaje.CODAPLI = Constantes.CODAPLI;
            mensaje.APLISER = Constantes.NOMBRE_APLICACION;
            mensaje.HOSTNAME = Constantes.GetHostName();
            mensaje.IP = Constantes.IP();
            mensaje.MENSAJE = "SERVICIO ACTIVO";
            return JsonConvert.SerializeObject(mensaje, Formatting.Indented);
            
        }
    }
}