using FirmaElectronicaService.Filter;
using FirmaElectronicaService.Models;
using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Threading.Tasks;
using System.Web;
using System.Web.Mvc;

namespace FirmaElectronicaService.Controllers
{
    [Authorization]

    public class DocumentosController : Controller
    {
        readonly log4net.ILog log = log4net.LogManager.GetLogger(
          System.Reflection.MethodBase.GetCurrentMethod().DeclaringType
      );

        public string Index()
        {
            return "Home";
        }                      

        [HttpPost]
        public string grabarFirma(Token obj)
        {
            string json = null;
            int resp = 0;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                DataBase db = new DataBase();
                resp = db.grabarFirma(obj);
                if (resp > 0)
                {
                    Mensaje mensaje = new Mensaje();
                    mensaje.ICONO = 1;
                    mensaje.MENSAJE = "Se grabo firma correctamente.";
                    json = JsonConvert.SerializeObject(mensaje, Formatting.Indented);
                }
                else
                {
                    Mensaje mensaje = new Mensaje();
                    mensaje.ICONO = 0;
                    mensaje.MENSAJE = "No se grabo firma";
                    json = JsonConvert.SerializeObject(mensaje, Formatting.Indented);
                }
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                json = ExceptionUtil.ExceptionJson(ex);
            }
            return json;
        }

        [HttpPost]
        public string getDocumentos(Token obj)
        {
            string json = "";

            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                DataBase db = new DataBase();
                DataTable dt = db.getDocumentos(obj);
                if (dt != null && dt.Rows.Count > 0)
                {
                    json = JsonConvert.SerializeObject(dt, Formatting.Indented);
                }
                else
                {
                    Mensaje mensaje = new Mensaje();
                    mensaje.ICONO = 0;
                    mensaje.MENSAJE = "No hay datos para mostrar";
                    
                    json = JsonConvert.SerializeObject(mensaje, Formatting.Indented);
                }
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                json = ExceptionUtil.ExceptionJsonList(ex);
            }

            return json;
        }

        [HttpPost]
        public string getDatosCredito(Token obj)
        {
            string json = "";

            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                DataBase db = new DataBase();
                DataTable dt = db.getDatosCredito(obj);
                if (dt != null && dt.Rows.Count > 0)
                {
                    json = JsonConvert.SerializeObject(dt, Formatting.Indented);
                }
                else
                {
                    Mensaje mensaje = new Mensaje();
                    mensaje.ICONO = 0;
                    mensaje.MENSAJE = "No hay datos para mostrar";                    
                    json = JsonConvert.SerializeObject(mensaje, Formatting.Indented);
                }
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                json = ExceptionUtil.ExceptionJsonList(ex);
            }

            return json;
        }

              
    }
}
