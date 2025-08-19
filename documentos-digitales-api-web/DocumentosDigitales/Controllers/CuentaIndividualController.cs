using Newtonsoft.Json;
using DocumentosDigitales.Filter;
using DocumentosDigitales.Models;
using System;
using System.Threading.Tasks;
using System.Web.Mvc;


namespace DocumentosDigitales.Controllers
{
    [Authorization]
    public class CuentaIndividualController : Controller
    {
        readonly log4net.ILog log = log4net.LogManager.GetLogger(
               System.Reflection.MethodBase.GetCurrentMethod().DeclaringType
           );
        // GET: CuentaIndividual
        /// <summary>
        /// Devuelve el pdf de la cuenta individual transaccional
        /// </summary>
        [HttpGet]
        public void descargar()
        {
            try
            {
                string Authorization = Request.Headers["Authorization"];
                string Origin = Request.Headers["Origin"];
                string asoid = ObjectUtil.GetStringOrNull(Request.Params["asoid"]);
                string istrim = ObjectUtil.GetStringOrNull(Request.Params["istrim"]);
                RequestCuentaIndividualTrans cuentaIndividualTrans = new RequestCuentaIndividualTrans();
                cuentaIndividualTrans.asoid = asoid;
                cuentaIndividualTrans.istrim = istrim;

                HttpClienteCustom httpCliente = new HttpClienteCustom();
                MemoryStreamCustom streamCustom = httpCliente.HttpClienteMemoryStreamCustom(Constantes.URL_DESCARGAR_CUENTA_INVIDUAL, cuentaIndividualTrans, Authorization, Origin);

                Response.Clear();
                Response.ContentType = streamCustom.ContentType;
                Response.AddHeader("Content-Disposition", string.Format("inline;filename={0}", streamCustom.FileName));
                Response.BinaryWrite(streamCustom.memoryStream.ToArray());
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
            }
        }
        /// <summary>
        /// Cuenta individual para la generación de pdfs en lote
        /// para el sistema de previsión social
        /// </summary>
        [HttpGet]
        public void descargarLote()
        {
            try
            {
                string Authorization = Request.Headers["Authorization"];
                string Origin = Request.Headers["Origin"];
                string asoid = ObjectUtil.GetStringOrNull(Request.Params["asoid"]);
                string istrim = ObjectUtil.GetStringOrNull(Request.Params["istrim"]);
                RequestCuentaIndividualLote cuentaIndividualLote = new RequestCuentaIndividualLote();
                cuentaIndividualLote.asoid = asoid;
                cuentaIndividualLote.istrim = istrim;
                HttpClienteCustom httpCliente = new HttpClienteCustom();
                MemoryStreamCustom streamCustom = httpCliente.HttpClienteMemoryStreamCustom(Constantes.URL_DESCARGAR_CUENTA_INVIDUAL_LOTE, cuentaIndividualLote, Authorization, Origin);

                Response.Clear();
                Response.ContentType = streamCustom.ContentType;
                Response.AddHeader("Content-Disposition", string.Format("inline;filename={0}", streamCustom.FileName));
                Response.BinaryWrite(streamCustom.memoryStream.ToArray());
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
            }
        }
        /// <summary>
        /// Cuenta individual que es visualizado desde los sistemas
        /// Sistema de créditos
        /// Sistema de previsión social
        /// Operaciones en línea
        /// App del docente
        /// Chatbot Whatsapp
        /// Sistema de asociados
        /// </summary>
        /// <param name="obj"></param>
        /// <returns></returns>
        [HttpPost]
        public FileContentResult getctaindividual(RequestCuenta obj)
        {
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });

                string Authorization = Request.Headers["Authorization"];
                string Origin = Request.Headers["Origin"];
                HttpClienteCustom httpCliente = new HttpClienteCustom();
                MemoryStreamCustom streamCustom = httpCliente.HttpClienteMemoryStreamCustom(Constantes.URL_DESCARGAR_CUENTA_INVIDUAL, obj, Authorization, Origin);
                return File(streamCustom.memoryStream.ToArray(), "application/pdf");
            }
            catch (Exception ex) {
                ExceptionUtil.GrabarError(ex);
            }
            return null;
        }
        /// <summary>
        /// Devolver la cuenta individual en datos
        /// Es llamado por la app del docente
        /// </summary>
        /// <param name="obj"></param>
        /// <returns></returns>
        [HttpPost]
        public string getctaindividualdata(RequestCuentaIndividualTrans obj)
        {
            string json = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });

                string Authorization = Request.Headers["Authorization"];
                string Origin = Request.Headers["Origin"];
                HttpClienteCustom httpCliente = new HttpClienteCustom();
                json = httpCliente.HttpCliente(Constantes.URL_DESCARGAR_CUENTA_INVIDUAL_DATA, obj, Authorization, Origin);
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                json = ExceptionUtil.ExceptionJson(ex);
            }
            return json;
        }
        /// <summary>
        /// Cuenta individual que se envía por correo electrónico encriptado
        /// </summary>
        /// <param name="obj"></param>
        /// <returns></returns>
        [HttpPost]
        public string enviarctaindividualEncrypt(RequestCuenta obj)
        {
            string json ="";
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });

                string Authorization = Request.Headers["Authorization"];
                string Origin = Request.Headers["Origin"];
                HttpClienteCustom httpCliente = new HttpClienteCustom();
                json = httpCliente.HttpCliente(Constantes.URL_ENVIAR_CUENTA_INVIDUAL, obj, Authorization, Origin);
            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJson(ex);
                ExceptionUtil.GrabarError(ex);
            }
            
            return json;
        }
        /// <summary>
        /// Cuanta individual que se visualiza desde el sistema cuenta individual masivo
        /// </summary>
        /// <param name="obj"></param>
        /// <returns></returns>
        [HttpPost]
        public FileContentResult getctaindividualMasivo(RequestCuenta obj)
        {
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });

                string Authorization = Request.Headers["Authorization"];
                string Origin = Request.Headers["Origin"];
                HttpClienteCustom httpCliente = new HttpClienteCustom();
                MemoryStreamCustom streamCustom = httpCliente.HttpClienteMemoryStreamCustom(Constantes.URL_DESCARGAR_CUENTA_INVIDUAL_MASIVO, obj, Authorization, Origin);
                return File(streamCustom.memoryStream.ToArray(), "application/pdf");
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
            }
            return null;
        }

        [HttpPost]
        public FileContentResult getDetalleAportesNoPagados(RequestCuenta obj)
        {
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });

                string Authorization = Request.Headers["Authorization"];
                string Origin = Request.Headers["Origin"];
                HttpClienteCustom httpCliente = new HttpClienteCustom();
                MemoryStreamCustom streamCustom = httpCliente.HttpClienteMemoryStreamCustom(Constantes.URL_DESCARGAR_DET_APORTES_NOPAGADOS, obj, Authorization, Origin);
                return File(streamCustom.memoryStream.ToArray(), "application/pdf");
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
            }
            return null;
        }

        /// <summary>
        /// Cuenta individual que es visualizado desde Operaciones en línea
        /// </summary>
        /// <param name="obj"></param>
        /// <returns></returns>
        [HttpPost]
        public JsonResult getCuentaIndividualxDocente(RequestCuenta obj)
        {
            ResponseCuentaIndividual response = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });

                string Authorization = Request.Headers["Authorization"];
                string Origin = Request.Headers["Origin"];
                HttpClienteCustom httpCliente = new HttpClienteCustom();
                response = httpCliente.HttpCliente<ResponseCuentaIndividual>(Constantes.URL_REP_CTAIND_X_DOCENTE, obj, Authorization, Origin);

                /* MemoryStreamCustom streamCustom = httpCliente.HttpClienteMemoryStreamCustom(Constantes.URL_DESCARGAR_CUENTA_INVIDUAL, obj, Authorization, Origin);
                 return File(streamCustom.memoryStream.ToArray(), "application/pdf");*/
            }
            catch (Exception ex)
            {
                String json = ExceptionUtil.ExceptionJson(ex);
                ExceptionUtil.GrabarError(ex);
                response = JsonConvert.DeserializeObject<ResponseCuentaIndividual>(json);
            }
            return Json(response);
        }
    }
}