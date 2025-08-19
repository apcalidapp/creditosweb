using DocumentosDigitalesService.Models;
using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Web;
using System.Web.Mvc;

namespace DocumentosDigitalesService.Controllers
{
    public class AfiliacionController : Controller
    {
        readonly log4net.ILog log = log4net.LogManager.GetLogger(
          System.Reflection.MethodBase.GetCurrentMethod().DeclaringType
      );


        [HttpPost]
        public string obtieneMaxNroIntentos()
        {
            string json = null;
            try
            {
                DataBase db = new DataBase();
                DataTable dt = db.obtenerIntentosTabla();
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
        public string guardarIntento(AsociadoRequest obj)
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
                resp = db.guardarIntento(obj);
                if (resp >= 0)
                {
                    Mensaje mensaje = new Mensaje();
                    mensaje.ICONO = 1;
                    mensaje.INTENTO = resp;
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
        public string obtenerAsociado(AsociadoRequest obj)
        {
            string json = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                DataBase db = new DataBase();
                DataTable dt = db.obtenerAsociado(obj);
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
        public string grabarsolicitudafiliacionBioFacial()
        {
            string json = "";

            try
            {
                string dni = "";
                if (Request.Params["dni"] != null)
                    dni = Request.Params["dni"];

                string codigofacial = "";
                if (Request.Params["codigofacial"] != null)
                    codigofacial = Request.Params["codigofacial"];

                string token = "";
                if (Request.Params["token"] != null)
                    token = Request.Params["token"];

                string nombre_archivo_pdf = "";
                if (Request.Params["nombre_archivo_pdf"] != null)
                    nombre_archivo_pdf = Request.Params["nombre_archivo_pdf"];

                string nombre_archivo_pdf2 = "";
                if (Request.Params["nombre_archivo_pdf2"] != null)
                    nombre_archivo_pdf2 = Request.Params["nombre_archivo_pdf2"];

                string nombre_archivo_pdf4 = "";
                if (Request.Params["nombre_archivo_pdf4"] != null)
                    nombre_archivo_pdf4 = Request.Params["nombre_archivo_pdf4"];

                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(dni, Formatting.Indented));
                });

                PRE_SOL_AFILIACION x = new PRE_SOL_AFILIACION();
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

                            if (file.Equals("file_pdf"))
                            {
                                x.cadaps_pdf = byteArray;
                            }

                            if (file.Equals("decla1_pdf"))
                            {
                                x.decla1_pdf = byteArray;
                            }

                            if (file.Equals("lpdp_pdf"))
                            {
                                x.lpdp_pdf = byteArray;
                            }

                        }
                        i = i + 1;
                    }
                }

                x.dni = dni;
                x.codigofacial = codigofacial;
                x.token = token;
                x.cadapsnombre_pdf = nombre_archivo_pdf;
                x.declanombre1_pdf = nombre_archivo_pdf2;
                x.lpdpnombre_pdf = nombre_archivo_pdf4;

                DataBase db = new DataBase();
                int resultado = db.grabarDocumentosLeadsBio(x);
                Mensaje mensaje = new Mensaje();
                if (resultado > 0)
                {
                    mensaje.ICONO = 1;
                    mensaje.MENSAJE = "SOLICITUD REGISTRADA CORRECTAMENTE. EN BREVE NOS COMUNICAREMOS CON USTED";
                }

                else
                {
                    mensaje.ICONO = -1;
                    mensaje.MENSAJE = "NO SE HA GRABADO LA SOLICITUD";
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
        public string obtenerValidacionBio(AsociadoRequest obj)
        {
            string json = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                DataBase db = new DataBase();
                DataTable dt = db.obtenerValidacionBio(obj);
                if (dt != null && dt.Rows.Count > 0)
                {
                    json = JsonConvert.SerializeObject(dt, Formatting.Indented);
                }
                else
                {
                    List<Mensaje> listMsj = new List<Mensaje>();
                    Mensaje mensaje = new Mensaje();
                    mensaje.ICONO = -1;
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
    }
}