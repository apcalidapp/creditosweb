using DocumentosDigitalesService.Filter;
using DocumentosDigitalesService.Models;
using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web;
using System.Web.Mvc;

namespace DocumentosDigitalesService.Controllers
{
    [Authorization]
    public class SolicitudBeneficioController : Controller
    {
        static readonly log4net.ILog log = log4net.LogManager.GetLogger(
           System.Reflection.MethodBase.GetCurrentMethod().DeclaringType
        );
        private DataBase db;
        public SolicitudBeneficioController()
        {
            db = new DataBase();
        }
        [HttpPost]
        public string ObtenerSolicitud(SIO_SOLICITUD_BENEFICIO_CAB obj)
        {
            string json = "";
            try
            {
                return db.ObtenerSolicitudBeneficio(obj);
            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJsonList(ex);
                ExceptionUtil.GrabarError(ex);
            }
            return json;
        }
        [HttpPost]
        public string ListarArchivosSolicitud(SIO_SOLICITUD_BENEFICIO_CAB obj)
        {
            string json = "";
            try
            {
                return db.ListarArchivosSolicitud(obj);
            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJsonList(ex);
                ExceptionUtil.GrabarError(ex);
            }
            return json;
        }
        [HttpPost]
        public FileContentResult ObtenerFileSolicitud(SIO_SOLICITUD_BENEFICIO_ADJ obj)
        {
            try
            {
                FileResultCustom file = db.ObtenerFileSolicitud(obj);
                if (file != null)
                    return File(file.fileContents, "application/pdf", file.fileName);
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
            }
            return null;
        }
        [HttpPost]
        public string UploadSolicitudFacial()
        {
            string json = null;
            try
            {
                string TIPSOL = ObjectUtil.GetStringOrNull(Request.Params["TIPSOL"]);
                string USUREG = ObjectUtil.GetStringOrNull(Request.Params["USUREG"]);
                string FIRMADOC = ObjectUtil.GetStringOrNull(Request.Params["FIRMADOC"]);
                string FLG_OBS = ObjectUtil.GetStringOrNull(Request.Params["FLG_OBS"]);
                string TOKEN = ObjectUtil.GetStringOrNull(Request.Params["TOKEN"]);
                string AUTDATOS = ObjectUtil.GetStringOrNull(Request.Params["AUTDATOS"]);

                SIO_SOLICITUD_BENEFICIO_CAB obj = new SIO_SOLICITUD_BENEFICIO_CAB();
                obj.CODSOL = ObjectUtil.GetDecimalOrNull(Request.Params["CODSOL"]);
                obj.TIPSOL = TIPSOL;
                obj.FIRMADOC = FIRMADOC;
                obj.CODBIOFACIAL = ObjectUtil.GetDecimalOrNull(Request.Params["CODBIOFACIAL"]);
                obj.FLG_OBS = FLG_OBS;
                obj.TOKEN = TOKEN;
                obj.AUTDATOS = AUTDATOS;
                List<SIO_SOLICITUD_BENEFICIO_ADJ> adjuntos = new List<SIO_SOLICITUD_BENEFICIO_ADJ>();
                
                var request = System.Web.HttpContext.Current.Request;
                if (request.Files.Count > 0)
                {
                    int i = 0;
                    foreach (string file in request.Files)
                    {
                        HttpPostedFile postedFile = request.Files[i];
                        if (!postedFile.FileName.Trim().Equals(""))
                        {
                            BinaryReader b = new BinaryReader(postedFile.InputStream);
                            byte[] byteArray = b.ReadBytes(postedFile.ContentLength);
                            SIO_SOLICITUD_BENEFICIO_ADJ archivo = new SIO_SOLICITUD_BENEFICIO_ADJ();
                            archivo.CODDOC = file;
                            archivo.NOMARC = postedFile.FileName;
                            archivo.FILEBYTES = byteArray;
                            archivo.ESTARC = 1;
                            adjuntos.Add(archivo);
                        }
                        i = i + 1;
                    }
                }
                
                decimal codigo = db.ActualizarSolicitudBeneficio(obj, adjuntos);
                Mensaje mensaje = new Mensaje();
                if (codigo > 0)
                {
                    mensaje.ICONO = 1;
                    mensaje.MENSAJE = "Se ha enviado la información correctamente";
                }
                else
                {
                    mensaje.MENSAJE = "Problemas en el envío de la información";
                }
                json = JsonConvert.SerializeObject(mensaje, Formatting.Indented);
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                json = ExceptionUtil.ExceptionJson(ex);
            }
            return json;
        }
        [HttpPost]
        public string GrabarIntentoSolicitudBeneficio(SIO_SOLICITUD_BENEFICIO_CAB obj)
        {
            string json = "";
            try
            {
                json= db.GrabarIntentoSolicitudBeneficio(obj);
            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJsonList(ex);
                ExceptionUtil.GrabarError(ex);
            }
            return json;
        }
        
        [HttpPost]
        public FileContentResult ObtenerArchivoDocuBeneficios(BeneficioRequest obj)
        {
            byte[] jsonarray = null;

            try
            {
                DataBase db = new DataBase();
                jsonarray = db.ObtenerArchivoDocuBeneficios(obj);
                if (jsonarray != null)
                    return File(jsonarray, "application/pdf", "archivo.pdf");
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
            }
            return null;
        }

        [HttpPost]
        public FileContentResult ObtenerArchivoDocuTramites(BeneficioRequest obj)
        {
            byte[] jsonarray = null;

            try
            {
                DataBase db = new DataBase();
                jsonarray = db.ObtenerArchivoDocuTramites(obj);
                if (jsonarray != null)
                    return File(jsonarray, "application/pdf", "archivo.pdf");
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
            }
            return null;
        }

        [HttpPost]
        public string listatipoDocumentosTramite(SIO_SOLICITUD_BENEFICIO_CAB obj)
        {
            string json = "";
            try
            {
                return db.listatipoDocumentosTramite(obj);
            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJsonList(ex);
                ExceptionUtil.GrabarError(ex);
            }
            return json;
        }

        [HttpPost]
        public string listarTipoDocumento(SIO_SOLICITUD_BENEFICIO_CAB obj)
        {
            string json = "";
            try
            {
                return db.listarTipoDocumento(obj);
            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJsonList(ex);
                ExceptionUtil.GrabarError(ex);
            }
            return json;
        }

        [HttpPost]
        public string grabaDocuTramites()
        {
            string json = null;
            try
            {
                string CODSOL = ObjectUtil.GetStringOrNull(Request.Params["CODSOL"]);
                string USUREG = ObjectUtil.GetStringOrNull(Request.Params["USUREG"]);

                if (CODSOL == null)
                {
                    throw new Exception("EL PARÁMETRO CÓDIGO DE LA SOLICITUD NO TIENE VALOR");
                }

                SIO_SOLICITUD_BENEFICIO_CAB obj = new SIO_SOLICITUD_BENEFICIO_CAB();
                obj.CODSOL = Int32.Parse(CODSOL);
                obj.ASODIR = USUREG;


                List<SIO_SOLICITUD_BENEFICIO_ADJ> adjuntos = new List<SIO_SOLICITUD_BENEFICIO_ADJ>();
                var request = System.Web.HttpContext.Current.Request;
                if (request.Files.Count > 0)
                {
                    int i = 0;
                    foreach (string file in request.Files)
                    {
                        HttpPostedFile postedFile = request.Files[i];
                        if (!postedFile.FileName.Trim().Equals(""))
                        {
                            BinaryReader b = new BinaryReader(postedFile.InputStream);
                            byte[] byteArray = b.ReadBytes(postedFile.ContentLength);
                            SIO_SOLICITUD_BENEFICIO_ADJ archivo = new SIO_SOLICITUD_BENEFICIO_ADJ();
                            archivo.CODDOC = file;
                            archivo.NOMARC = postedFile.FileName;
                            archivo.FILEBYTES = byteArray;
                            archivo.ESTARC = 1;
                            adjuntos.Add(archivo);
                        }
                        i = i + 1;
                    }
                }

                decimal codigo = db.grabarDocumentosTramites(obj, adjuntos);
                Mensaje mensaje = new Mensaje();
                if (codigo > 0)
                {
                    mensaje.ICONO = 1;
                    mensaje.MENSAJE = "Se ha actualizado correctamente la solicitud de beneficio";
                }
                else
                {
                    mensaje.MENSAJE = "No se ha actualizado la solicitud de beneficio";
                }
                json = JsonConvert.SerializeObject(mensaje, Formatting.Indented);
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                json = ExceptionUtil.ExceptionJson(ex);
            }
            return json;
        }

        [HttpPost]
        public string UpdateSolicitudDocumento()
        {
            string json = null;
            try
            {
                string TIPSOL = ObjectUtil.GetStringOrNull(Request.Params["TIPSOL"]);
                string CODSOL = ObjectUtil.GetStringOrNull(Request.Params["CODSOL"]);
                string USUREG = ObjectUtil.GetStringOrNull(Request.Params["USUREG"]);
                string FIRMADOC = ObjectUtil.GetStringOrNull(Request.Params["FIRMADOC"]);
                string CODBIOFACIAL = ObjectUtil.GetStringOrNull(Request.Params["CODBIOFACIAL"]);
                string FLG_OBS = ObjectUtil.GetStringOrNull(Request.Params["FLG_OBS"]);
                string TOKEN = ObjectUtil.GetStringOrNull(Request.Params["TOKEN"]);
                string AUTDATOS = ObjectUtil.GetStringOrNull(Request.Params["AUTDATOS"]);

                SIO_SOLICITUD_BENEFICIO_CAB obj = new SIO_SOLICITUD_BENEFICIO_CAB();
                obj.CODSOL = Convert.ToDecimal(CODSOL);
                obj.TIPSOL = TIPSOL;
                obj.FIRMADOC = FIRMADOC;
                if (CODBIOFACIAL != null)
                    obj.CODBIOFACIAL = Convert.ToInt32(CODBIOFACIAL);
                obj.FLG_OBS = FLG_OBS;
                obj.TOKEN = TOKEN;
                obj.AUTDATOS = AUTDATOS;
                List<SIO_SOLICITUD_BENEFICIO_ADJ> adjuntos = new List<SIO_SOLICITUD_BENEFICIO_ADJ>();
                
                decimal codigo = db.ActualizarSolicitudBeneficio(obj, adjuntos);
                Mensaje mensaje = new Mensaje();
                if (codigo > 0)
                {
                    mensaje.ICONO = 1;
                    mensaje.MENSAJE = "Se ha enviado la información correctamente";
                }
                else
                {
                    mensaje.MENSAJE = "Problemas en el envío de la información";
                }
                json = JsonConvert.SerializeObject(mensaje, Formatting.Indented);
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                json = ExceptionUtil.ExceptionJson(ex);
            }
            return json;
        }
    }
}