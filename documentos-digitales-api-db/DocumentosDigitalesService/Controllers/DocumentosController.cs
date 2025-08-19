using DocumentosDigitalesService.Filter;
using DocumentosDigitalesService.Models;
using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Net.Http;
using System.Net.Mail;
using System.Threading.Tasks;
using System.Web;
using System.Web.Mvc;

namespace DocumentosDigitalesService.Controllers
{
    [Authorization]
    public class DocumentosController : Controller
    {
        static readonly log4net.ILog log = log4net.LogManager.GetLogger(
           System.Reflection.MethodBase.GetCurrentMethod().DeclaringType
        );
        // GET: /Documentos/
        // POST: /Documentos/actualizaDocumentosRequisito
        [HttpPost]
        public string actualizaDocumentosRequisito(DocRequisito obj)
        {
            string json = "";

            //obtener request
            DocRequisito x = new DocRequisito();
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

                        if (file.Equals("docpdf01"))
                        {
                            x.imgpdf01 = byteArray;
                            x.coddoc01 = obj.coddoc01;
                        }
                        if (file.Equals("docpdf02"))
                        {
                            x.imgpdf02 = byteArray;
                            x.coddoc02 = obj.coddoc02;
                        }
                        if (file.Equals("docpdf03"))
                        {
                            x.imgpdf03 = byteArray;
                            x.coddoc03 = obj.coddoc03;
                        }
                        if (file.Equals("docpdf04"))
                        {
                            x.imgpdf04 = byteArray;
                            x.coddoc04 = obj.coddoc04;
                        }
                        if (file.Equals("docpdf05"))
                        {
                            x.imgpdf05 = byteArray;
                            x.coddoc05 = obj.coddoc05;
                        }
                        if (file.Equals("docpdf06"))
                        {
                            x.imgpdf06 = byteArray;
                            x.coddoc06 = obj.coddoc06;
                        }
                        if (file.Equals("docpdf07"))
                        {
                            x.imgpdf07 = byteArray;
                            x.coddoc07 = obj.coddoc07;
                        }
                        if (file.Equals("docpdf08"))
                        {
                            x.imgpdf08 = byteArray;
                            x.coddoc08 = obj.coddoc08;
                        }
                        if (file.Equals("docpdf09"))
                        {
                            x.imgpdf09 = byteArray;
                            x.coddoc09 = obj.coddoc09;
                        }
                        if (file.Equals("docpdf10"))
                        {
                            x.imgpdf10 = byteArray;
                            x.coddoc10 = obj.coddoc10;
                        }
                        if (file.Equals("docpdf11"))
                        {
                            x.imgpdf11 = byteArray;
                            x.coddoc11 = obj.coddoc11;
                        }
                        if (file.Equals("docpdf12"))
                        {
                            x.imgpdf12 = byteArray;
                            x.coddoc12 = obj.coddoc12;
                        }
                        if (file.Equals("file_pdf_total"))
                        {
                            x.imgpdftotal = byteArray;
                        }
                    }
                    i = i + 1;
                }
            }

            x.asoid = obj.asoid;
            x.ideval = obj.ideval;
            x.usuario = obj.usuario;

            x.coddoc01 = obj.coddoc01;

            try
            {
                DataBase db = new DataBase();
                int respuesta = db.actualizarImagenRequisito(x);
                if (respuesta > 0)
                {
                    MensajeDeprecated mensaje = new MensajeDeprecated();
                    mensaje.icono = 1;
                    mensaje.mensaje = "Imagen actualizada";
                    mensaje.success = true;
                    json = JsonConvert.SerializeObject(mensaje, Formatting.Indented);

                }
                else
                {
                    MensajeDeprecated mensaje = new MensajeDeprecated();
                    mensaje.icono = 0;
                    mensaje.mensaje = "No se actualizó imagen";
                    mensaje.success = true;
                    json = JsonConvert.SerializeObject(mensaje, Formatting.Indented);
                }
            }
            catch (Exception ex)
            {
                string error = ex.Message.Replace("'", "").Replace("\n", "").Replace("\t", "").Replace("\r", "");
                MensajeDeprecated mensaje = new MensajeDeprecated();
                mensaje.icono = 0;
                mensaje.mensaje = error;
                mensaje.success = true;
                json = JsonConvert.SerializeObject(mensaje, Formatting.Indented);
                ExceptionUtil.GrabarError(ex);
            }

            return json;
        }

        // POST: /Documentos/getPdf
        [HttpPost]
        public FileContentResult getSolicitudDocPdf(DocRequisito obj)
        {
            byte[] jsonarray = null;

            try
            {
                DataBase db = new DataBase();
                jsonarray = db.obtenerSolDocPdf(obj);
                if (jsonarray != null)
                    return File(jsonarray, "application/pdf", "archivo.pdf");
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
            }
            return null;
        }
        /// <summary>
        /// Metodo HTTP POST, Listar los documentos del crédito
        /// {
        ///   "ASOID":"0000001415",
        ///   "CREDID":"012002240002446"
        /// }
        /// </summary>
        /// <param name="obj">RequestAsoidCredid</param>
        /// <returns>Cadena de texto en formato application/json</returns>
        [HttpPost]
        public string getImagenes(RequestAsoidCredid obj)
        {
            string json = "";

            try
            {
                DataBase db = new DataBase();
                json = db.obtenerImagenes(obj);
            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJsonList(ex);
                ExceptionUtil.GrabarError(ex);
            }

            return json;
        }
        /// <summary>
        /// Metodo HTTP POST, Obtener archivo por tipo de documento del crédito
        /// {
        ///   "ASOID":"0000001415",
        ///   "CREDID":"012002240002446",
        ///   "CODTIPDOC":"07"
        /// }
        /// </summary>
        /// <param name="obj">RequestTipoDocCredito</param>
        /// <returns>FileContentResult</returns>
        [HttpPost]
        public FileContentResult ObtenerArchivoPorDocumento(RequestTipoDocCredito obj)
        {
            byte[] jsonarray = null;

            try
            {
                DataBase db = new DataBase();
                jsonarray = db.ObtenerArchivoPorDocumento(obj);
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
        public string EnviarCorreoMensajeFacial(RequestCorreoMensajeFacial obj)
        {
            string json = "";
            try
            {
                RequestTipoDocCredito credito = new RequestTipoDocCredito();
                credito.ASOID = obj.ASOID;
                credito.CREDID = obj.CREDID;
                credito.CODTIPDOC = "07";

                var contentType = new System.Net.Mime.ContentType(System.Net.Mime.MediaTypeNames.Application.Pdf);
                DataBase db = new DataBase();
                Attachment reportAttachment = new Attachment(new MemoryStream(db.ObtenerArchivoPorDocumento(credito)), contentType);
                reportAttachment.ContentDisposition.FileName = "DocumentacionDelCredito.pdf";

                List<Attachment> attachs = new List<Attachment>();
                attachs.Add(reportAttachment);

                string plantilla = ObjectUtil.getPlantillaCreditoHtml();
                if (obj.ASOAPENOMDNI != null)
                    plantilla = plantilla.Replace("[DOCENTE]", obj.ASOAPENOMDNI);

                List<string> para = new List<string>();
                para.Add(obj.EMAIL);
                EmailType typeemail = new EmailType();
                typeemail.Asunto = "DOCUMENTACIÓN DEL CRÉDITO EN LÍNEA";
                typeemail.De = "creditos@derrama.org.pe";
                typeemail.NombreCorreoDe = "DERRAMA MAGISTERIAL";
                typeemail.Html = true;
                typeemail.Para = para;
                typeemail.AdjuntosStream = attachs;
                typeemail.Mensaje = plantilla;

                EmailSmtp email = new EmailSmtp();
                Mensaje motivo = email.EnviaEmail(typeemail);
                json = JsonConvert.SerializeObject(motivo);
            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJsonList(ex);
                ExceptionUtil.GrabarError(ex);
            }
            return json;
        }

        [HttpPost]
        public string mensajetasapromocional(RequestCredito obj)
        {
            string json = "";
            try
            {
                DataBase db = new DataBase();
                return db.mensaje_tasa_promocional(obj);
            }
            catch (Exception ex)
            {
                string error = ex.Message.Replace("'", "").Replace("\n", "").Replace("\t", "").Replace("\r", "");
                List<MensajeDeprecated> lista = new List<MensajeDeprecated>();
                MensajeDeprecated mensaje = new MensajeDeprecated();
                mensaje.icono = 0;
                mensaje.mensaje = error;
                mensaje.success = true;
                lista.Add(mensaje);
                json = JsonConvert.SerializeObject(lista, Formatting.Indented);
                ExceptionUtil.GrabarError(ex);
            }
            return json;
        }
        /// <summary>
        /// Metodo HTTP POST, Obtener el crédito
        /// {
        ///   "ASOID":"0000001415",
        ///   "CREDID":"012002240002446
        /// }
        /// </summary>
        /// <param name="obj">RequestAsoidCredid</param>
        /// <returns>Cadena de texto en formato application/json</returns>
        [HttpPost]
        public string obtenercredito(RequestAsoidCredid obj)
        {
            string json = "";
            try
            {
                DataBase db = new DataBase();
                return db.obtenercredito(obj);
            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJsonList(ex);
                ExceptionUtil.GrabarError(ex);
            }
            return json;
        }
        [HttpPost]
        public string obtenercronograma(RequestCredito obj)
        {
            string json = "";
            try
            {
                DataBase db = new DataBase();
                return db.obtenercronograma(obj);
            }
            catch (Exception ex)
            {
                string error = ex.Message.Replace("'", "").Replace("\n", "").Replace("\t", "").Replace("\r", "");
                List<MensajeDeprecated> lista = new List<MensajeDeprecated>();
                MensajeDeprecated mensaje = new MensajeDeprecated();
                mensaje.icono = 0;
                mensaje.mensaje = error;
                mensaje.success = true;
                lista.Add(mensaje);
                json = JsonConvert.SerializeObject(lista, Formatting.Indented);
                ExceptionUtil.GrabarError(ex);
            }
            return json;
        }
        [HttpPost]
        public string obtenerasociado(RequestAsociado obj)
        {
            string json = "";
            try
            {
                DataBase db = new DataBase();
                return db.obtenerasociado(obj);
            }
            catch (Exception ex)
            {
                string error = ex.Message.Replace("'", "").Replace("\n", "").Replace("\t", "").Replace("\r", "");
                List<MensajeDeprecated> lista = new List<MensajeDeprecated>();
                MensajeDeprecated mensaje = new MensajeDeprecated();
                mensaje.icono = 0;
                mensaje.mensaje = error;
                mensaje.success = true;
                lista.Add(mensaje);
                json = JsonConvert.SerializeObject(lista, Formatting.Indented);
                ExceptionUtil.GrabarError(ex);
            }
            return json;
        }
        [HttpPost]
        public string obtenersolicitud(RequestCredito obj)
        {
            string json = "";
            try
            {
                DataBase db = new DataBase();
                return db.obtenersolicitud(obj);
            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJsonList(ex);
                ExceptionUtil.GrabarError(ex);
            }
            return json;
        }
        [HttpPost]
        public string obtenerpagosabono(RequestCredito obj)
        {
            string json = "";
            try
            {
                DataBase db = new DataBase();
                return db.obtenerpagosabono(obj);
            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJsonList(ex);
                ExceptionUtil.GrabarError(ex);
            }
            return json;
        }
        [HttpPost]
        public string cuotasencobranza(RequestCredito obj)
        {
            string json = "";
            try
            {
                DataBase db = new DataBase();
                return db.cuotasencobranza(obj);
            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJsonList(ex);
                ExceptionUtil.GrabarError(ex);
            }
            return json;
        }
        [HttpPost]
        public string obtener_cre_par_gen_sis()
        {
            string json = "";
            try
            {
                DataBase db = new DataBase();
                return db.obtener_cre_par_gen_sis();
            }
            catch (Exception ex)
            {
                string error = ex.Message.Replace("'", "").Replace("\n", "").Replace("\t", "").Replace("\r", "");
                List<MensajeDeprecated> lista = new List<MensajeDeprecated>();
                MensajeDeprecated mensaje = new MensajeDeprecated();
                mensaje.icono = 0;
                mensaje.mensaje = error;
                mensaje.success = true;
                lista.Add(mensaje);
                json = JsonConvert.SerializeObject(lista, Formatting.Indented);
                ExceptionUtil.GrabarError(ex);
            }
            return json;
        }
        [HttpPost]
        public string guardarIntento(RequestAsoidCredid obj)
        {
            string json = "";
            try
            {
                DataBase db = new DataBase();
                return db.guardarIntento(obj);
            }
            catch (Exception ex)
            {
                string error = ex.Message.Replace("'", "").Replace("\n", "").Replace("\t", "").Replace("\r", "");
                MensajeDeprecated mensaje = new MensajeDeprecated();
                mensaje.icono = 0;
                mensaje.mensaje = error;
                mensaje.success = true;
                json = JsonConvert.SerializeObject(mensaje, Formatting.Indented);
                ExceptionUtil.GrabarError(ex);
            }
            return json;
        }
        [HttpPost]
        public string procesardocumentodigital()
        {
            string json = "";
            try
            {
                string documentos = ObjectUtil.GetStringOrNull(Request.Params["DOCUMENTOS"]);
                string asoid = ObjectUtil.GetStringOrNull(Request.Params["ASOID"]);
                string credid = ObjectUtil.GetStringOrNull(Request.Params["CREDID"]);
                string usureg = ObjectUtil.GetStringOrNull(Request.Params["USUREG"]);
                decimal? CODBIOFACIAL = ObjectUtil.GetDecimalOrNull(Request.Params["CODBIOFACIAL"]);
                string TOKEN = ObjectUtil.GetStringOrNull(Request.Params["TOKEN"]);
                decimal? opcion = ObjectUtil.GetDecimalOrNull(Request.Params["OPCION"]);
                string RECOGERDOC = ObjectUtil.GetStringOrNull(Request.Params["RECOGERDOC"]);

                CRE301_DOCUMENTO a = new CRE301_DOCUMENTO();
                a.ASOID = asoid;
                a.CREDID = credid;
                a.CODBIOFACIAL = CODBIOFACIAL;
                a.TOKEN = TOKEN;
                a.USUREG = usureg;
                a.TIPOFIRMA = "E";
                a.OPCION = opcion;
                a.RECOGERDOC = RECOGERDOC;
                List<CRE301_DOCUMENTO> lista = new List<CRE301_DOCUMENTO>();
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
                            CRE301_DOCUMENTO x = new CRE301_DOCUMENTO();
                            x.ASOID = asoid;
                            x.CREDID = credid;
                            if (file.Equals("file_dni"))
                            {
                                x.TIPODOC = "06";
                                x.NOMBREFILE = "dni.pdf";
                            }
                            if (file.Equals("file_contrato_credito"))
                            {
                                x.TIPODOC = "01";
                                x.NOMBREFILE = "contato de credito.pdf";
                            }
                            if (file.Equals("file_hoja_resumen"))
                            {
                                x.TIPODOC = "02";
                                x.NOMBREFILE = "hoja de resumen.pdf";
                            }
                            if (file.Equals("file_carta_autorizacion"))
                            {
                                x.TIPODOC = "03";
                                x.NOMBREFILE = "carta de autorizacion planilla.pdf";
                            }
                            if (file.Equals("file_carta_autorizacion_onp"))
                            {
                                x.TIPODOC = "04";
                                x.NOMBREFILE = "carta de autorizacion onp.pdf";
                            }
                            if (file.Equals("file_pagare"))
                            {
                                x.TIPODOC = "05";
                                x.NOMBREFILE = "pagare.pdf";
                            }
                            if (file.Equals("file_compradeuda"))
                            {
                                x.TIPODOC = "11";
                                x.NOMBREFILE = "Convenio de compra de deuda.pdf";
                            }
                            if (file.Equals("file_pagodeuda"))
                            {
                                x.TIPODOC = "12";
                                x.NOMBREFILE = "Autorización de pago de deudas y desembolso.pdf";
                            }
                            if (file.Equals("documentos"))
                            {
                                x.TIPODOC = "07";
                                x.NOMBREFILE = documentos;
                            }
                            if (file.Equals("file_notaabono"))
                            {
                                x.TIPODOC = "08";
                                x.NOMBREFILE = "nota de abono.pdf";
                            }
                            if (file.Equals("file_lpdp"))
                            {
                                x.TIPODOC = "13";
                                x.NOMBREFILE = "lpdp.pdf";
                            }
                            if (file.Equals("file_solicitud_credito"))
                            {
                                x.TIPODOC = "00";
                                x.NOMBREFILE = "solicitud de credito.pdf";
                            }
                            if (file.Equals("file_formacion_termino_condiciones"))
                            {
                                x.TIPODOC = "14";
                                x.NOMBREFILE = "DocumentoFormacionTermCond.pdf";
                            }
                            if (file.Equals("file_formacion_auto_desembolso"))
                            {
                                x.TIPODOC = "15";
                                x.NOMBREFILE = "DocumentoFormacionAutDesem.pdf";
                            }
                            if (file.Equals("file_formacion_adenda_convenio"))
                            {
                                x.TIPODOC = "16";
                                x.NOMBREFILE = "DocumentoFormacionAdendaConvenio.pdf";
                            }
                            if (file.Equals("file_declaracion_jurada"))
                            {
                                x.TIPODOC = "17";
                                x.NOMBREFILE = "Declaracion juarada.pdf";
                            }
                            if (file.Equals("file_seguro_desgravamen"))
                            {
                                x.TIPODOC = "18";
                                x.NOMBREFILE = "Seguro de desgravamen.pdf";
                            }

                            x.USUREG = usureg;
                            x.BYTES = byteArray;
                            lista.Add(x);
                        }
                        i = i + 1;
                    }
                }
                DataBase db = new DataBase();
                decimal respuesta = db.procesardocumentodigital(a, lista);
                Mensaje msj = new Mensaje();
                if (respuesta > 0)
                {
                    msj.ICONO = 1;
                    msj.MENSAJE = "SE HA REALIZADO EL RECONOCIMIENTO FACIAL CORRECTAMENTE";
                }
                else
                {
                    if (respuesta == -2)
                    {
                        msj.ICONO = 1;
                        msj.MENSAJE = "LA DOCUMENTACIÓN DIGITAL YA SE ENCUENTRA REGISTRADO";
                    }
                    else
                    {
                        msj.ICONO = 0;
                        msj.MENSAJE = "HAY PROBLEMAS EN EL RECONOCIMIENTO FACIAL";
                    }
                }
                json = JsonConvert.SerializeObject(msj, Formatting.Indented);
            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJson(ex);
                ExceptionUtil.GrabarError(ex);
            }
            return json;
        }
        /// <summary>
        /// Actualizar documentos de créditos (digital)
        /// </summary>
        /// <returns></returns>
        [HttpPost]
        public string actualizardocumentodigital()
        {
            string json = "";
            try
            {
                string documentos = null;
                if (Request.Params["DOCUMENTOS"] != null)
                    documentos = Request.Params["DOCUMENTOS"].ToString();
                string asoid = null;
                if (Request.Params["ASOID"] != null)
                    asoid = Request.Params["ASOID"].ToString();
                string credid = null;
                if (Request.Params["CREDID"] != null)
                    credid = Request.Params["CREDID"].ToString();
                string usureg = null;
                if (Request.Params["USUREG"] != null)
                    usureg = Request.Params["USUREG"].ToString();

                List<CRE301_DOCUMENTO> lista = new List<CRE301_DOCUMENTO>();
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
                            CRE301_DOCUMENTO x = new CRE301_DOCUMENTO();
                            x.ASOID = asoid;
                            x.CREDID = credid;
                            if (file.Equals("file_dni"))
                            {
                                x.TIPODOC = "06";
                                x.NOMBREFILE = "dni.pdf";
                            }
                            if (file.Equals("file_contrato_credito"))
                            {
                                x.TIPODOC = "01";
                                x.NOMBREFILE = "contato de credito.pdf";
                            }
                            if (file.Equals("file_hoja_resumen"))
                            {
                                x.TIPODOC = "02";
                                x.NOMBREFILE = "hoja de resumen.pdf";
                            }
                            if (file.Equals("file_carta_autorizacion"))
                            {
                                x.TIPODOC = "03";
                                x.NOMBREFILE = "carta de autorizacion planilla.pdf";
                            }
                            if (file.Equals("file_carta_autorizacion_onp"))
                            {
                                x.TIPODOC = "04";
                                x.NOMBREFILE = "carta de autorizacion onp.pdf";
                            }
                            if (file.Equals("file_pagare"))
                            {
                                x.TIPODOC = "05";
                                x.NOMBREFILE = "pagare.pdf";
                            }
                            if (file.Equals("file_autorizacion_firma_bio"))
                            {
                                x.TIPODOC = "10";
                                x.NOMBREFILE = "Carta Autorización Proceso Firma Biometrica Facial.pdf";
                            }
                            if (file.Equals("file_compradeuda"))
                            {
                                x.TIPODOC = "11";
                                x.NOMBREFILE = "Convenio de compra de deuda.pdf";
                            }
                            if (file.Equals("file_pagodeuda"))
                            {
                                x.TIPODOC = "12";
                                x.NOMBREFILE = "Autorización de pago de deudas y desembolso.pdf";
                            }
                            if (file.Equals("file_notaabono"))
                            {
                                x.TIPODOC = "08";
                                x.NOMBREFILE = "nota de abono.pdf";
                            }
                            if (file.Equals("documentos"))
                            {
                                x.TIPODOC = "07";
                                x.NOMBREFILE = documentos;
                            }
                            if (file.Equals("file_lpdp"))
                            {
                                x.TIPODOC = "13";
                                x.NOMBREFILE = "lpdp.pdf";
                            }
                            if (file.Equals("file_solicitud_credito"))
                            {
                                x.TIPODOC = "00";
                                x.NOMBREFILE = "solicitud de credito.pdf";
                            }

                            if (file.Equals("file_formacion_termino_condiciones"))
                            {
                                x.TIPODOC = "14";
                                x.NOMBREFILE = "Convenio Formación - Términos y Condiciones.pdf";
                            }
                            if (file.Equals("file_formacion_auto_desembolso"))
                            {
                                x.TIPODOC = "15";
                                x.NOMBREFILE = "Convenio Formación - Autorización de Desembolso.pdf";
                            }
                            if (file.Equals("file_formacion_adenda_convenio"))
                            {
                                x.TIPODOC = "16";
                                x.NOMBREFILE = "Convenio Formación - Adenda del Crédito.pdf";
                            }
                            if (file.Equals("file_declaracion_jurada"))
                            {
                                x.TIPODOC = "17";
                                x.NOMBREFILE = "DeclaracionJuarada.pdf";
                            }
                            if (file.Equals("file_seguro_desgravamen"))
                            {
                                x.TIPODOC = "18";
                                x.NOMBREFILE = "SeguroDesgravamen.pdf";
                            }                          


                            x.USUREG = usureg;
                            x.BYTES = byteArray;
                            lista.Add(x);
                        }
                        i = i + 1;
                    }
                }
                DataBase db = new DataBase();
                int respuesta = db.actualizardocumentodigital(lista);
                Mensaje msj = new Mensaje();
                if (respuesta > 0)
                {
                    msj.ICONO = 1;
                    msj.MENSAJE = "SE HA ACTUALIZADO CORRECTAMENTE LOS DOCUMENTOS";
                }
                else
                {
                    if (respuesta == -2)
                    {
                        msj.ICONO = 0;
                        msj.MENSAJE = "EL CRÉDITO NO ES DE RECONOCIMIENTO FACIAL, NO SE PUEDE ACTUALIZAR DOCUMENTOS";
                    }
                    else
                    {
                        msj.ICONO = 0;
                        msj.MENSAJE = "HAY PROBLEMAS EN LA ACTUALIZACIÓN DE DOCUMENTOS";
                    }
                }
                json = JsonConvert.SerializeObject(msj, Formatting.Indented);
            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJson(ex);
                ExceptionUtil.GrabarError(ex);
            }
            return json;
        }

        [HttpPost]
        public string procesardocumentodigitalPrevision()
        {
            string json = "";
            try
            {
                string asodni = null;
                if (Request.Params["asodni"] != null)
                    asodni = Request.Params["asodni"].ToString();

                string token = null;
                if (Request.Params["token"] != null)
                    token = Request.Params["token"].ToString();

                string codbiofacial = null;
                if (Request.Params["CODBIOFACIAL"] != null)
                    codbiofacial = Request.Params["CODBIOFACIAL"].ToString();

                string nombres = null;
                if (Request.Params["nombres"] != null)
                    nombres = Request.Params["nombres"].ToString();

                string apellidos = null;
                if (Request.Params["apellidos"] != null)
                    apellidos = Request.Params["apellidos"].ToString();

                string celular = null;
                if (Request.Params["celular"] != null)
                    celular = Request.Params["celular"].ToString();

                string correo = null;
                if (Request.Params["correo"] != null)
                    correo = Request.Params["correo"].ToString();

                string fecemidoc = null;
                if (Request.Params["fecemidoc"] != null)
                    fecemidoc = Request.Params["fecemidoc"].ToString();

                string fecexpdoc = null;
                if (Request.Params["fecexpdoc"] != null)
                    fecexpdoc = Request.Params["fecexpdoc"].ToString();

                string flgnocaduca = null;
                if (Request.Params["flgnocaduca"] != null)
                    flgnocaduca = Request.Params["flgnocaduca"].ToString();

                string flgvalidoreniec = null;
                if (Request.Params["flgvalidoreniec"] != null)
                    flgvalidoreniec = Request.Params["flgvalidoreniec"].ToString();

                string procesofinal = null;
                if (Request.Params["procesofinal"] != null)
                    procesofinal = Request.Params["procesofinal"].ToString();

                string origen = null;
                if (Request.Params["origen"] != null)
                    origen = Request.Params["origen"].ToString();

                string usuario = null;
                if (Request.Params["usuario"] != null)
                    usuario = Request.Params["usuario"].ToString();

                string sfe_token = null;
                if (Request.Params["sfe_token"] != null)
                    sfe_token = Request.Params["sfe_token"].ToString();

                string codlead = null;
                if (Request.Params["codlead"] != null)
                    codlead = Request.Params["codlead"].ToString();

                string nrogescam = null;
                if (Request.Params["nrogescam"] != null)
                    nrogescam = Request.Params["nrogescam"].ToString();

                string codaudio = null;
                if (Request.Params["codaudio"] != null)
                    codaudio = Request.Params["codaudio"].ToString();

                string canal = null;
                if (Request.Params["canal"] != null)
                    canal = Request.Params["canal"].ToString();

                string latitude = ObjectUtil.GetStringOrNull(Request.Params["LATITUDE"]) ?? "";
                string longitude = ObjectUtil.GetStringOrNull(Request.Params["LONGITUDE"]) ?? "";
                string lpdp = ObjectUtil.GetStringOrNull(Request.Params["LPDP"]) ?? "";


                PRESOLWEB a = new PRESOLWEB();
                a.asodni = asodni;
                a.token = token;
                a.codbiofacial = codbiofacial;
                a.nombres = nombres;
                a.apellidos = apellidos;
                a.celular = celular;
                a.correo = correo;
                a.fecemidoc = fecemidoc;
                a.fecexpdoc = fecexpdoc;
                a.flgnocaduca = flgnocaduca;
                a.flgvalidoreniec = flgvalidoreniec;
                a.procesofinal = procesofinal;
                a.usuario = usuario;
                a.origen = origen;
                a.sfe_token = sfe_token;
                if (codlead != null)
                    a.codlead = decimal.Parse(codlead);
                if (nrogescam != null)
                    a.nrogescam = decimal.Parse(nrogescam);
                if (codaudio != null)
                    a.codaudio = decimal.Parse(codaudio);
                a.canal = canal;
                a.latitude = latitude;
                a.longitude = longitude;
                a.lpdp = lpdp;

                List<PRESOLWEBDOC> lista = new List<PRESOLWEBDOC>();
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
                            PRESOLWEBDOC x = new PRESOLWEBDOC();

                            if (file.Equals("file_autorizacion_descuento"))
                            {
                                x.codtipdoc = "01";
                                x.nomarc = "autorizacion_descuento.pdf";
                            }
                            if (file.Equals("file_declaracion_asociado"))
                            {
                                x.codtipdoc = "02";
                                x.nomarc = "declaracion_asociado.pdf";
                            }

                            x.usuario = usuario;
                            x.arcdata = byteArray;
                            lista.Add(x);
                        }
                        i = i + 1;
                    }
                }
                DataBase db = new DataBase();
                int respuesta = db.procesardocumentodigitalPrevision(a, lista);
                MensajeSolicitudAfiliacion msj = new MensajeSolicitudAfiliacion();
                if (respuesta > 0)
                {
                    msj.icono = 1;
                    msj.mensaje = "HAZ CONCLUIDO EXITOSAMENTE TU PROCESO DE AFILIACIÓN A DERRAMA MAGISTERIAL. CONFIRMAREMOS TU AFILIACIÓN MEDIANTE UN CORREO DE BIENVENIDA";
                    msj.codsol = respuesta;
                }
                else
                {
                    if (respuesta == -2)
                    {
                        msj.icono = 1;
                        msj.mensaje = "LA DOCUMENTACIÓN DIGITAL YA SE ENCUENTRA REGISTRADA.";
                    }
                    else
                    {
                        msj.icono = 0;
                        msj.success = false;
                        msj.mensaje = "HAY PROBLEMAS EN EL RECONOCIMIENTO FACIAL.";
                    }
                }
                json = JsonConvert.SerializeObject(msj, Formatting.Indented);
            }
            catch (Exception ex)
            {
                string error = ex.Message.Replace("'", "").Replace("\n", "").Replace("\t", "").Replace("\r", "");
                MensajeDeprecated mensaje = new MensajeDeprecated();
                mensaje.icono = 0;
                mensaje.mensaje = error;
                mensaje.success = true;
                json = JsonConvert.SerializeObject(mensaje, Formatting.Indented);
            }
            return json;
        }


        [HttpPost]
        public string guardarTokenBioIntento(TokenResponse t)
        {
            string json = "";
            try
            {
                DataBase db = new DataBase();
                return db.guardarTokenBioIntento(t);
            }
            catch (Exception ex)
            {
                string error = ex.Message.Replace("'", "").Replace("\n", "").Replace("\t", "").Replace("\r", "");
                MensajeDeprecated mensaje = new MensajeDeprecated();
                mensaje.icono = 0;
                mensaje.mensaje = error;
                mensaje.success = true;
                json = JsonConvert.SerializeObject(mensaje, Formatting.Indented);
            }
            return json;
        }
        /// <summary>
        /// Metodo HTTP POST, Lista los documentos de creditos para la impresion
        /// </summary>
        /// <param name="obj"></param>
        /// <returns></returns>
        [HttpPost]
        public string listarDocumentosCreditosImpresion(CRE301_IMPRIME_DOC obj)
        {
            string json = null;
            try
            {
                DataBase db = new DataBase();
                json = db.listarDocumentosCreditosImpresion(obj);
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                json = ExceptionUtil.ExceptionJsonList(ex);
            }
            return json;
        }
        [HttpPost]
        public string obtenerestadocuenta(RequestCredito obj)
        {
            string json = "";
            try
            {
                DataBase db = new DataBase();
                return db.obtenerestadocuenta(obj);
            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJsonList(ex);
                ExceptionUtil.GrabarError(ex);
            }
            return json;
        }

        [HttpPost]
        public string obtenerDatosCompraDeuda(RequestCompraDeuda obj)
        {
            string json = "";
            try
            {
                DataBase db = new DataBase();
                return db.obtenerCompraDeuda(obj);
            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJsonList(ex);
                ExceptionUtil.GrabarError(ex);
            }
            return json;
        }
        [HttpPost]
        public string SustentoCompraDeuda()
        {
            try
            {
                string CODCOMDEUDET = "";
                if (Request.Params["CODCOMDEUDET"] != null)
                    CODCOMDEUDET = Request.Params["CODCOMDEUDET"];

                string USUREG = "";
                if (Request.Params["USUREG"] != null)
                    USUREG = Request.Params["USUREG"];

                var request = System.Web.HttpContext.Current.Request;
                byte[] byteArray = null;
                if (request.Files.Count > 0)
                {
                    int i = 0;
                    foreach (string file in request.Files)
                    {
                        HttpPostedFile postedFile = request.Files[i];
                        if (!postedFile.FileName.Trim().Equals(""))
                        {
                            BinaryReader b = new BinaryReader(postedFile.InputStream);
                            byteArray = b.ReadBytes(postedFile.ContentLength);
                        }
                        i = i + 1;
                    }
                }
                DataBase db = new DataBase();
                int respuesta = db.UpdateSustentoCompraDeuda(CODCOMDEUDET, USUREG, byteArray);
                Mensaje mensaje = new Mensaje();
                if (respuesta > 0)
                {
                    mensaje.ICONO = 1;
                    mensaje.MENSAJE = "ARCHIVO CARGADO CORRECTAMENTE";
                }
                else
                {
                    mensaje.MENSAJE = "NO SE HA CARGADO EL ARCHIVO";
                }
                return JsonConvert.SerializeObject(mensaje, Formatting.Indented);
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                return ExceptionUtil.ExceptionJson(ex);
            }
        }
        [HttpPost]
        public FileContentResult ObtenerSustentoCompraDeuda(SIO_COMPRA_DEUDA_DET obj)
        {
            byte[] jsonarray = null;

            try
            {
                DataBase db = new DataBase();
                jsonarray = db.ObtenerSustentoCompraDeuda(obj);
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
        public string get_EECC_detalle_cab(Token obj)
        {
            string json = "";
            try
            {
                DataBase db = new DataBase();
                DataTable dt = db.get_EECC_detalle_cab(obj);
                json = JsonConvert.SerializeObject(dt, Formatting.Indented);
            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJsonList(ex);
                ExceptionUtil.GrabarError(ex);
            }
            return json;
        }

        [HttpPost]
        public string get_EECC_detalle_det(EECCDetalle obj)
        {
            string json = "";
            try
            {
                DataBase db = new DataBase();
                DataTable dt = db.get_EECC_detalle_det(obj);
                json = JsonConvert.SerializeObject(dt, Formatting.Indented);
            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJsonList(ex);
                ExceptionUtil.GrabarError(ex);
            }
            return json;
        }

        [HttpPost]
        public string getDatosCredito(RequestCredito obj)
        {
            string json = "";
            try
            {
                DataBase db = new DataBase();
                return db.getDatosCreditos(obj);
            }
            catch (Exception ex)
            {
                string error = ex.Message.Replace("'", "").Replace("\n", "").Replace("\t", "").Replace("\r", "");
                List<MensajeDeprecated> lista = new List<MensajeDeprecated>();
                MensajeDeprecated mensaje = new MensajeDeprecated();
                mensaje.icono = 0;
                mensaje.mensaje = error;
                mensaje.success = true;
                lista.Add(mensaje);
                json = JsonConvert.SerializeObject(lista, Formatting.Indented);
                ExceptionUtil.GrabarError(ex);
            }
            return json;
        }
        /// <summary>
        /// Metodo HTTP POST, Lista los documentos de creditos almacenados en DB2ADMIN.CRE301_DOCUMENTO
        /// </summary>
        /// <param name="obj"></param>
        /// <returns></returns>
        [HttpPost]
        public string listarDocumentosCreditos(Entidad obj)
        {
            string json = null;
            try
            {
                DataBase db = new DataBase();
                json = db.listarDocumentosCreditos(obj);
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                json = ExceptionUtil.ExceptionJsonList(ex);
            }
            return json;
        }

        [HttpPost]
        public string validaDocuCre(Token obj)
        {
            string json = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                DataBase db = new DataBase();
                DataTable dt = db.validaDocuCre(obj);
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

        /// <summary>
        /// Metodo HTTP POST, Lista los agendamientos de compra de deuda
        /// </summary>
        /// <param name="obj"></param>
        /// <returns></returns>
        [HttpPost]
        public string listarAgendamientoCompraDeuda(RequestAgendamiento obj)
        {
            string json = null;
            try
            {
                DataBase db = new DataBase();
                json = db.listarAgendamientoCompraDeuda(obj);
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                json = ExceptionUtil.ExceptionJsonList(ex);
            }
            return json;
        }

        /// <summary>
        /// Metodo HTTP POST, Lista las compras de deuda con tipo de desembolso CHEQUE CD para la autorización de recojo de cheques
        /// </summary>
        /// <param name="obj"></param>
        /// <returns></returns>
        [HttpPost]
        public string listarAutorizacionRecojoCheques(RequestAutoRecoCheque obj)
        {
            string json = null;
            try
            {
                DataBase db = new DataBase();
                json = db.listarAutorizacionRecojoCheques(obj);
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                json = ExceptionUtil.ExceptionJsonList(ex);
            }
            return json;
        }

        [HttpPost]
        public string obtenerEstadoLpdpxUnidad(RequestLpdp obj)
        {
            string json = "";
            try
            {
                DataBase db = new DataBase();
                string resp = db.obtenerEstadoLpdpxUnidad(obj);
                Mensaje mensaje = new Mensaje()
                {
                    ICONO = 1,
                    MENSAJE = resp,
                };
                json = JsonConvert.SerializeObject(mensaje, Formatting.Indented);

            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJsonList(ex);
                ExceptionUtil.GrabarError(ex);
            }
            return json;
        }

        [HttpPost]
        public string listarCombinacionesAutoDescuento(RequestCredito obj)
        {
            string json = null;
            try
            {
                DataBase db = new DataBase();
                json = db.listarCombinacionesAutoDescuento(obj);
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

