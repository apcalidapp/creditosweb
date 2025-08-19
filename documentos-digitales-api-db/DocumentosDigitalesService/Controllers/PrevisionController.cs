using DocumentosDigitalesService.Filter;
using DocumentosDigitalesService.Models;
using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Web;
using System.Web.Mvc;

namespace DocumentosDigitalesService.Controllers
{
    [Authorization]
    public class PrevisionController : Controller
    {
        readonly log4net.ILog log = log4net.LogManager.GetLogger(System.Reflection.MethodBase.GetCurrentMethod().DeclaringType);

        
        [HttpPost]
        public string obtenerReporteResumenFSC(RequestReportePrevision obj)
        {
            string json = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });

                DataBase db = new DataBase();
                json = db.obtenerReporteResumenFSC(obj);
            
            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJsonList(ex);
                ExceptionUtil.GrabarError(ex);
            }
            return json;
        }


        [HttpPost]
        public string obtenerReporteDetalleFSC(RequestReportePrevision obj)
        {
            string json = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });

                DataBase db = new DataBase();
                json = db.obtenerReporteDetalleFSC(obj);
                
            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJson(ex);
                ExceptionUtil.GrabarError(ex);
            }
            return json;
        }

        [HttpPost]
        public string obtenerReporteCargosyAbonos(RequestReportePrevision obj)
        {
            string json = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });

                DataBase db = new DataBase();
                json=db.getCargosyAbonos(obj);                
            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJson(ex);
                ExceptionUtil.GrabarError(ex);
            }
            return json;
        }

        [HttpPost]
        public string obtenerReporteAceptacionExpediente(RequestReportePrevision obj)
        {
            string json = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });

                DataBase db = new DataBase();
                json = db.getAceptacionExpediente(obj);

            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJson(ex);
                ExceptionUtil.GrabarError(ex);
            }
            return json;
        }


        [HttpPost]
        public string obtenerReporteCronogramaPagos(RequestReportePrevision obj)
        {
            string json = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });

                DataBase db = new DataBase();
                json = db.obtenerLiqCronogramaPagos(obj);

            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJsonList(ex);
                ExceptionUtil.GrabarError(ex);
            }
            return json;
        }

        [HttpPost]
        public string obtenerReporteCronogramaDetalle(LidCronoCredCab obj)
        {
            string json = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });

                DataBase db = new DataBase();
                json = db.obtenerLiqCronogramaDetalle(obj.ASOID, obj.CREDID);

            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJson(ex);
                ExceptionUtil.GrabarError(ex);
            }
            return json;
        }


        [HttpPost]
        public string obtenerTiposDocumentosPrevision(RequestTipoDocumento obj)
        {
            string json = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });

                DataBase db = new DataBase();
                json = db.obtenerTiposDocumentosPrevision(obj);

            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJson(ex);
                ExceptionUtil.GrabarError(ex);
            }
            return json;
        }

        [HttpPost]
        public string obtenerReporteValidacionExpediente(RequestReportePrevision obj)
        {
            string json = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });

                DataBase db = new DataBase();
                json = db.obtenerLiqValidacion(obj);

            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJsonList(ex);
                ExceptionUtil.GrabarError(ex);
            }
            return json;
        }

        [HttpPost]
        public String obtenerReporteHojaLiquidacionBeneficio(RequestReportePrevision obj)
        {
            string json = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });

                DataBase db = new DataBase();
                json = db.obtenerLiquidacion(obj);


            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJson(ex);
                ExceptionUtil.GrabarError(ex);
            }
            return json;
        }



    }
}