using FirmaElectronicaService.Models;
using Newtonsoft.Json;
using System.Data;
using System.Threading.Tasks;
using System;
using System.Web.Mvc;
using FirmaElectronicaService.Filter;
using System.Collections.Generic;

namespace FirmaElectronicaService.Controllers
{
    [Authorization]
    public class ValidacionIdentidadController : Controller
    {
        readonly log4net.ILog log = log4net.LogManager.GetLogger(
          System.Reflection.MethodBase.GetCurrentMethod().DeclaringType
      );
        [HttpPost]
        public string getInfReniecDocente(GetInfoReniecDocenteRequest obj)
        {
            string json = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                DataBase db = new DataBase();
                DataTable dt = db.getInfReniecDocente(obj);
                if (dt != null && dt.Rows.Count > 0)
                {
                    json = JsonConvert.SerializeObject(dt, Formatting.Indented);
                }
                else
                {
                    List<Mensaje> listMsj = new List<Mensaje>();
                    Mensaje mensaje = new Mensaje();
                    mensaje.ICONO = 0;
                    mensaje.MENSAJE = "No hay datos para mostrar";
                    listMsj.Add(mensaje);
                    json = JsonConvert.SerializeObject(listMsj, Formatting.Indented);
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
        public string grabarTokenRechazado(grabarTokenRechazadoRequest obj)
        {
            string json = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                DataBase db = new DataBase();
                db.grabarTokenRechazado(obj);
                Mensaje mensaje = new Mensaje() { 
                    ICONO = 1
                };
                json = JsonConvert.SerializeObject(mensaje, Formatting.Indented);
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