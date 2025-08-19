using DocumentosDigitalesService.Filter;
using DocumentosDigitalesService.Models;
using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Linq;
using System.Net.Http;
using System.Net.Mail;
using System.Threading.Tasks;
using System.Web;
using System.Web.Mvc;

namespace DocumentosDigitalesService.Controllers
{
    [Authorization]
    public class CartaBeneficiariosController : Controller
    {
        static readonly log4net.ILog log = log4net.LogManager.GetLogger(
           System.Reflection.MethodBase.GetCurrentMethod().DeclaringType
        );
        // GET: CartaBeneficiarios
        private DataBase db;
        public CartaBeneficiariosController()
        {
            db = new DataBase();
        }
        [HttpPost]
        public string GrabarIntentoCartaBeneficiarios(SIO_CARTA_BEN_MOV obj)
        {
            string json = "";
            try
            {
                json = db.GrabarIntentoCartaBeneficiarios(obj);
            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJson(ex);
                ExceptionUtil.GrabarError(ex);
            }
            return json;
        }
        [HttpPost]
        public string getCartaBenCabecera(SIO_CARTA_BEN_MOV obj)
        {
            string json = "";
            try
            {
                json = db.getCartaBenCabecera(obj);
            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJsonList(ex);
                ExceptionUtil.GrabarError(ex);
            }
            return json;
        }
        [HttpPost]
        public string getBeneficiarios(SIO_CARTA_BEN_MOV obj)
        {
            string json = "";
            try
            {
                json = db.getBeneficiarios(obj);
            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJsonList(ex);
                ExceptionUtil.GrabarError(ex);
            }
            return json;
        }
        [HttpPost]
        public string actSolCartaBenxFirmaElec_Regular()
        {
            string json = null;
            SIO_CARTA_BEN_MOV obj = new SIO_CARTA_BEN_MOV();
            obj.ASODNI = ObjectUtil.GetStringOrNull(Request.Params["ASODNI"]);
            obj.CODCARBEN = ObjectUtil.GetDecimalOrNull(Request.Params["CODCARBEN"]);
            obj.CODBIOFACIAL = ObjectUtil.GetDecimalOrNull(Request.Params["CODBIOFACIAL"]);
            obj.TOKEN = ObjectUtil.GetStringOrNull(Request.Params["TOKEN"]);
            obj.PROCESOFINAL = ObjectUtil.GetStringOrNull(Request.Params["PROCESOFINAL"]);

            log.Info("obj.TOKEN=" + obj.TOKEN);
            //obtener request            
            var request = System.Web.HttpContext.Current.Request;
            if (request.Files.Count > 0)
            {
                int i = 0;
                bool existe = false;
                foreach (string file in request.Files)
                {
                    HttpPostedFile postedFile = request.Files[i];
                    if (!postedFile.FileName.Trim().Equals(""))
                    {
                        BinaryReader b = new BinaryReader(postedFile.InputStream);
                        byte[] byteArray = b.ReadBytes(postedFile.ContentLength);
                        ArchivoEntity objarc = new ArchivoEntity();

                        if (file.Equals("file_dni_pdf"))
                        {
                            objarc.FILE = byteArray;
                            objarc.TIPODOC = "01"; //01: dni; 02:cb; 03:archivo total o final
                            existe = true;
                            obj.ARCHIVOS.Add(objarc);
                        }
                        if (file.Equals("file_cb_pdf"))
                        {
                            objarc.FILE = byteArray;
                            if (existe)
                                objarc.TIPODOC = "02";
                            else
                                objarc.TIPODOC = "03";

                            obj.ARCHIVOS.Add(objarc);

                        }
                        if (file.Equals("file_total_pdf"))
                        {
                            objarc.FILE = byteArray;
                            objarc.TIPODOC = "03";
                            obj.ARCHIVOS.Add(objarc);
                        }
                    }
                    i = i + 1;
                }
            }

            try
            {
                Mensaje mensaje = new Mensaje();
                int respuesta = db.actSolCartaBenxFirmaElec_Regular(obj);
                if (respuesta > 0)
                {
                    mensaje.ICONO = 1;
                    if (obj.PROCESOFINAL.Equals("BIOFACIAL"))
                    {
                        mensaje.MENSAJE = "Carta de Beneficiarios firmada correctamente";
                    }
                    else
                    {
                        mensaje.MENSAJE = "Documentos enviados correctamente";
                    }

                    json = JsonConvert.SerializeObject(mensaje, Formatting.Indented);

                }
                else
                {
                    mensaje.MENSAJE = "No se grabó la carta correctamente";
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
        public string EnviarCorreoCincoIntentosFallidos(RequestCorreoCincoIntentosFallidos obj)
        {
            string json = "";
            try
            {
                string smotivo = "Cinco intentos fallidos de toma de foto";

                string plantilla = ObjectUtil.getHtmlIntentosFallidos();
                plantilla = plantilla.Replace("[DOCENTE]", obj.ASOAPENOM);
                plantilla = plantilla.Replace("[MENSAJE]", "El proceso de registro de Carta de Beneficiarios no ha sido culminada, por el motivo : " + smotivo + ", en breve nos comunicaremos con usted.");
                plantilla = plantilla.Replace("[MENSAJE2]", "Le agradeceríamos registrar su Carta de Beneficiarios a través de cualquiera de nuestra oficinas, adjuntando copia de su DNI.");
                List<string> para = new List<string>();
                para.Add(obj.CORREO);
                EmailType typeemail = new EmailType();
                typeemail.Asunto = "RECHAZO CARTA DE BENEFICIARIOS";
                typeemail.De = "consultasbeneficios@derrama.org.pe";
                typeemail.NombreCorreoDe = "DERRAMA MAGISTERIAL";
                typeemail.Html = true;
                typeemail.Para = para;
                typeemail.Mensaje = plantilla;

                EmailSmtp emailx = new EmailSmtp();
                Mensaje motivo = emailx.EnviaEmail(typeemail);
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
        public string EnviarCorreoDocumentosCredito(RequestCorreoDocumentosCredito objr)
        {
            string json = "";
            try
            {
                DataBase db = new DataBase();
                string jsonCredito = db.obtenercredito(new RequestAsoidCredid() { ASOID = objr.ASOID, CREDID = objr.CREDID } );
                List<CreditoEntity> list = JsonConvert.DeserializeObject<List<CreditoEntity>>(jsonCredito);
                CreditoEntity entity = null;
                if (list != null && list.Count > 0)
                {
                    entity = list[0];
                }

                List<Attachment> attachs = new List<Attachment>();
                if (objr.documentosKeysString.Split(',').Contains("01"))
                {
                    DocumentoContratoCreditoV2 documentoContratoCredito = new DocumentoContratoCreditoV2();
                    MemoryStream menStreamContrato = documentoContratoCredito.crearContratoCreditoPdf(entity, false);

                    Attachment attachment_contrato = new Attachment(new MemoryStream(menStreamContrato.ToArray()), new System.Net.Mime.ContentType(System.Net.Mime.MediaTypeNames.Application.Pdf));
                    attachment_contrato.ContentDisposition.FileName = "ContratoCredito.pdf";
                    attachs.Add(attachment_contrato);
                }

                RequestCredito obj = new RequestCredito()
                {
                    asoid = objr.ASOID,
                    credid = objr.CREDID
                };

                if (objr.documentosKeysString.Split(',').Contains("02"))
                {
                    string json_cronograma =  db.obtenercronograma(obj);
                    List<CronogramaEntity> cronograma = JsonConvert.DeserializeObject<List<CronogramaEntity>>(json_cronograma);
                    CronogramaEntity cron = null;
                    if (cronograma != null && cronograma.Count > 0)
                    {
                        cron = cronograma[0];
                    }

                    DocumentoHojaResumenWebV2 documentoHojaResumen = new DocumentoHojaResumenWebV2();
                    MemoryStream memStreamHojaResumen = documentoHojaResumen.crearHojaResumen(entity, cronograma, false);

                    Attachment attachment_hoja_resumen = new Attachment(new MemoryStream(memStreamHojaResumen.ToArray()), new System.Net.Mime.ContentType(System.Net.Mime.MediaTypeNames.Application.Pdf));
                    attachment_hoja_resumen.ContentDisposition.FileName = "HojaResumen.pdf";
                    attachs.Add(attachment_hoja_resumen);
                }
                if (objr.documentosKeysString.Split(',').Contains("03"))
                {
                    DocumentoAutorizacionDescuento x = new DocumentoAutorizacionDescuento();
                    MemoryStream memStreamAutorizacionDescuento = x.crearAutorizacionDescuentoPdf(entity, false);
                    string nameFileAutorizacion = "AutorizacionDescuentoPanilla.pdf";

                    Attachment attachment_autorizacion = new Attachment(new MemoryStream(memStreamAutorizacionDescuento.ToArray()), new System.Net.Mime.ContentType(System.Net.Mime.MediaTypeNames.Application.Pdf));
                    attachment_autorizacion.ContentDisposition.FileName = nameFileAutorizacion;
                    attachs.Add(attachment_autorizacion);
                }
                if (objr.ASOTIPID.Equals("CE") &&
                     (entity != null && entity.NROAUTONP != null && !entity.NROAUTONP.Equals("")) &&
                    (objr.REGPENID.Equals("02") || objr.REGPENID.Equals("04")))
                {
                    entity.REGPENDES = objr.REGPENDES;
                    entity.REGPENID = objr.REGPENID;
                    DocumentoAutorizacionDescuentoCEyONP x = new DocumentoAutorizacionDescuentoCEyONP();
                    MemoryStream memStreamAutorizacionDescuento = x.crearAutorizacionPdf(entity, objr.NombreAnio, false);
                    string nameFileAutorizacion = "AutorizacionDescuentoONP.pdf";

                    Attachment attachment_autorizacion = new Attachment(new MemoryStream(memStreamAutorizacionDescuento.ToArray()), new System.Net.Mime.ContentType(System.Net.Mime.MediaTypeNames.Application.Pdf));
                    attachment_autorizacion.ContentDisposition.FileName = nameFileAutorizacion;
                    attachs.Add(attachment_autorizacion);
                }
                if (objr.documentosKeysString.Split(',').Contains("05"))
                {
                    DocumentoPagare documentoPagare = new DocumentoPagare();
                    MemoryStream memStreamPagare = documentoPagare.crearPagarePdf(entity, false);

                    Attachment attachment_pagare = new Attachment(new MemoryStream(memStreamPagare.ToArray()), new System.Net.Mime.ContentType(System.Net.Mime.MediaTypeNames.Application.Pdf));
                    attachment_pagare.ContentDisposition.FileName = "Pagare.pdf";
                    attachs.Add(attachment_pagare);
                }

                string mensaje = "Usted s&#243;lo debe descargar e imprimir los documentos adjuntos. L&#233;alos atentamente y una vez firmados y digitalizados s&#250;balos en la opci&#243;n <strong>CAPTURA DE DOCUMENTOS</strong> de la aplicaci&#243;n m&#243;vil. <br/><br/><strong>MUY IMPORTANTE!</strong><br>";
                mensaje = mensaje + "ASEG&#218;RESE QUE LA FOTO TOMADA MUESTRE TODA LA INFORMACI&#211;N DEL DOCUMENTO Y ESTA SEA LEGIBLE, ESTE ES UN REQUISITO INDISPENSABLE PARA LA APROBACI&#211;N DE SU CR&#201;DITO.<br/><br/><strong>MUCHAS GRACIAS</strong>";

                string plantilla = ObjectUtil.getPlantillaGeneralHtml();
                plantilla = plantilla.Replace("[DOCENTE]", entity.ASOAPENOM);
                plantilla = plantilla.Replace("[MENSAJE]", mensaje);

                List<string> para = new List<string>();
                para.Add(objr.EMAIL);
                EmailType typeemail = new EmailType();
                typeemail.Asunto = "DOCUMENTOS DEL CRÉDITO EN LÍNEA";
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
        public string validaDocuCartaBenBioFacial(SIO_CARTA_BEN_MOV obj)
        {
            string json = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                DataBase db = new DataBase();
                DataTable dt = db.validaDocuCartaBenBioFacial(obj);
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