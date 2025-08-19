using DocumentosDigitalesService.Filter;
using DocumentosDigitalesService.Models;
using iTextSharp.text.pdf;
using iTextSharp.text;
using Newtonsoft.Json;
using Org.BouncyCastle.Crypto.IO;
using System;
using System.Collections.Generic;
using System.Configuration;
using System.IO;
using System.Net.Http;
using System.Net.Mail;
using System.Threading.Tasks;
using System.Web.Mvc;

namespace DocumentosDigitalesService.Controllers
{
    [Authorization]
    public class CuentaController : Controller
    {
        readonly log4net.ILog log = log4net.LogManager.GetLogger(
          System.Reflection.MethodBase.GetCurrentMethod().DeclaringType

      );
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
            string json = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });

                DataBase db = new DataBase();
                json = db.getctaindividual(obj);
                CuentaIndividual objCuenta = JsonConvert.DeserializeObject<CuentaIndividual>(json);

                if (objCuenta.RESULTADO[0].SUCCESS == 1)
                {
                    DocumentoCuentaIndividual cuenta = new DocumentoCuentaIndividual();
                    MemoryStream mstream = cuenta.crearCuentaIndividual(objCuenta.CABECERA[0], objCuenta.DETALLE, objCuenta.RESULTOTAL[0], objCuenta.APORTES,false);
                    return File(mstream.ToArray(), "application/pdf");
                }

            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJson(ex);
                ExceptionUtil.GrabarError(ex);
            }
            return File(new MemoryStream().ToArray(), "application/pdf");
        }
        /// <summary>
        /// Cuenta individual para la generación de pdfs en lote
        /// para el sistema de previsión social
        /// </summary>
        /// <param name="obj"></param>
        /// <returns></returns>
        [HttpPost]
        public FileContentResult getctaindividualLote(RequestAsoid obj)
        {
            string json = null;
            Document documentTotal = null;
            PdfCopy writer = null;
            MemoryStream memStream = new MemoryStream();
            PdfImportedPage page = null;

            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });

                int caracter = obj.asoid.IndexOf(";");
                if (caracter > 0)
                    obj.asoid = obj.asoid+";";

                String[] elementos = obj.asoid.Split(';');

                foreach (String elemento in elementos) {
                    DataBase db = new DataBase();
                    RequestCuenta objAsoid = new RequestCuenta();
                    objAsoid.istrim = obj.istrim;
                    objAsoid.asoid = elemento;
                    json = db.getctaindividual(objAsoid);
                    CuentaIndividual objCuenta = JsonConvert.DeserializeObject<CuentaIndividual>(json);

                    if (objCuenta.RESULTADO[0].SUCCESS == 1)
                    {
                        DocumentoCuentaIndividual cuenta = new DocumentoCuentaIndividual();
                        MemoryStream mstream = cuenta.crearCuentaIndividual(objCuenta.CABECERA[0], objCuenta.DETALLE, objCuenta.RESULTOTAL[0], objCuenta.APORTES, false);
                        PdfReader reader = new PdfReader(mstream.ToArray());
                        int numberOfPages = reader.NumberOfPages;

                        if (documentTotal == null)
                        {
                            documentTotal = new Document(reader.GetPageSizeWithRotation(1));
                            writer = new PdfCopy(documentTotal, memStream);
                            documentTotal.Open();
                        }
                        for (int j = 0; j < numberOfPages;)

                        {
                            ++j;
                            page = writer.GetImportedPage(reader, j);
                            writer.AddPage(page);
                        }
                    }
                }
                documentTotal.Close();
                writer.Close();

                return File(memStream.ToArray(), "application/pdf");
            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJson(ex);
                ExceptionUtil.GrabarError(ex);
            }
            return File(new MemoryStream().ToArray(), "application/pdf");
        }
        /// <summary>
        /// Información de la cuenta individual que se usa para 
        /// generar el documento resumen y detalle para la 
        /// liquidación en previsión social y data para el app del docente
        /// </summary>
        /// <param name="obj"></param>
        /// <returns></returns>
        [HttpPost]
        public string getctaindividualData(RequestCuenta obj)
        {
            string json = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                DataBase db = new DataBase();
                json = db.getctaindividual(obj);
            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJson(ex);
                ExceptionUtil.GrabarError(ex);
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
            string json = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                DataBase db = new DataBase();
                CuentaIndividual objCuenta = JsonConvert.DeserializeObject<CuentaIndividual>(db.getctaindividual(obj));

                if (objCuenta.RESULTADO[0].SUCCESS == 1)
                {
                    DocumentoCuentaIndividual cuenta = new DocumentoCuentaIndividual();
                    MemoryStream mstream = cuenta.crearCuentaIndividual(objCuenta.CABECERA[0], objCuenta.DETALLE, objCuenta.RESULTOTAL[0], objCuenta.APORTES, true);
                    //return File(mstream.ToArray(), "application/pdf");

                    if (obj.celular != null && !obj.celular.Equals(""))
                    {
                        string URL_SMS = ConfigurationManager.AppSettings.Get("URL_GENERAL");

                        string sms = "Se envio su estado de cuenta individual de aportes a su correo electronico " + obj.email;
                        FormUrlEncodedContent encodedContent = new FormUrlEncodedContent(new[]{
                                                new KeyValuePair<string, string>("celular", obj.celular),
                                                new KeyValuePair<string, string>("mensaje", sms)
                                        });

                        HttpClient httpClient = new HttpClient();
                        HttpRequestMessage requestMessage = new HttpRequestMessage(HttpMethod.Post, httpClient.BaseAddress);
                        HttpResponseMessage responseMessage = httpClient.PostAsync(URL_SMS, encodedContent).Result;
                        responseMessage.EnsureSuccessStatusCode();
                        string json_sms = responseMessage.Content.ReadAsStringAsync().Result;
                        responseMessage.Dispose();
                        httpClient.Dispose();

                        SMSReponse sms_response = JsonConvert.DeserializeObject<SMSReponse>(json_sms);
                        if (sms_response.estado != 1)
                        {
                            log.Error(sms_response);
                        }
                    }
                    if (obj.email != null && !obj.email.Equals(""))
                    {
                        var contentType = new System.Net.Mime.ContentType(System.Net.Mime.MediaTypeNames.Application.Pdf);
                        Attachment reportAttachment = new Attachment(new MemoryStream(mstream.ToArray()), contentType);
                        reportAttachment.ContentDisposition.FileName = "CuentaIndividual.pdf";

                        List<Attachment> attachs = new List<Attachment>();
                        attachs.Add(reportAttachment);

                        String text = "Agradecemos la confianza depositada en nuestra instituci&#243;n y en esta oportunidad te enviamos el estado de tu <strong>Cuenta Individual</strong>. Para acceder a este documento  revisa el archivo adjunto e ingresa con tu n&#250;mero de <strong>DNI como contrase&#241;a</strong>.<br/><br/>";
                        text = text + "Reiteramos nuestro compromiso en servirte mejor, trabajando en tu beneficio y el de tu familia.<br/><br/> ";
                        text = text + "Atentamente,<br/> ";
                        text = text + "<strong>DM Previsión Social</strong>";

                        string plantilla = getPlantillaHtml();
                        plantilla = plantilla.Replace("[DOCENTE]", objCuenta.CABECERA[0].ASOAPENOMDNI);
                        plantilla = plantilla.Replace("[MENSAJE]", text);

                        List<string> para = new List<string>();
                        para.Add(obj.email);
                        EmailType typeemail = new EmailType();
                        typeemail.Asunto = "Derrama Magisterial - ENVÍO DE ESTADO DE CUENTA INDIVIDUAL";
                        typeemail.De = "canalmovil@derrama.org.pe";
                        typeemail.NombreCorreoDe = "DERRAMA MAGISTERIAL";
                        typeemail.Html = true;
                        typeemail.Para = para;
                        typeemail.AdjuntosStream = attachs;
                        typeemail.Mensaje = plantilla;

                        EmailSmtp email = new EmailSmtp();
                        Mensaje motivo = email.EnviaEmail(typeemail);
                        if (motivo.ICONO != 1)
                        {
                            log.Error(motivo);
                            Mensaje msj = new Mensaje();
                            msj.ICONO = 0;
                            msj.MENSAJE = "no se envió el correo electrónico";
                            json = JsonConvert.SerializeObject(msj, Formatting.Indented);
                        }
                        else
                        {
                            Mensaje msj = new Mensaje();    
                            msj.ICONO = 1;
                            msj.MENSAJE = "Se envió el correo electrónico correctamente";
                            json = JsonConvert.SerializeObject(msj, Formatting.Indented);
                        }
                    }
                }
                else
                {
                    Mensaje msj = new Mensaje();
                    msj.ICONO = 0;
                    msj.MENSAJE = objCuenta.RESULTADO[0].RESPONSE;
                    json = JsonConvert.SerializeObject(msj, Formatting.Indented);

                }

            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJson(ex);
                ExceptionUtil.GrabarError(ex);
                log.Error(ex);
            }    
            return json;
        }

        public static string getPlantillaHtml()
        {
            String html = "<table bgcolor='#E5E5E5' border='0' cellpadding='0' cellspacing='0' width='100%'>"
                + "    <tr>"
                + "        <td align='center'>"
                + "            <div align='center'>"
                + "                <table bgcolor='#ffffff' border='0' cellpadding='0' cellspacing='0' width='670'>"
                + "                    <tr>"
                + "                        <td align='center'>"
                + "                            <div align='center'>"
                + "                                <table border='0' cellpadding='0' cellspacing='0' width='93%'>"
                + "                                    <tr><td><img src='https://repositorio.derrama.org.pe/logderrama.png' height='60' width='350' alt='DERRAMA MAGISTERIAL' border='0'></td></tr>"
                + "                                </table>"
                + "                            </div>"
                + "                        </td>"
                + "                    </tr>"
                + "                    <tr>"
                + "                        <td align='center'>"
                + "                            <div align='center'>"
                + "                                <table border='0' cellpadding='0' cellspacing='0' width='90%'>"
                + "                                    <tr>"
                + "                                        <td height='20'></td>"
                + "                                    </tr>"
                + "                                    <tr>"
                + "                                        <td>"
                + "                                            <p align='justify' style='color:#666666; font-size:14px; font-family:Helvetica,Arial,sans-serif'>"
                + "                                                Estimado profesor(a)  <b>[DOCENTE]</b>"
                + "                                            </p>"
                + "                                            <br />"
                + "                                        </td>"
                + "                                    </tr>"
                + "                                    <tr>"
                + "                                        <td align='justify'>"
                + "                                            <span style='color: rgb(102, 102, 102); font-size: 14px; font-family: Helvetica, Arial, sans-serif, serif, EmojiFont;'>[MENSAJE]"
                + "                                            </span>"
                + "                                        </td>"
                + "                                    </tr>"
                + "                                </table>"
                + "                            </div>"
                + "                        </td>"
                + "                    </tr>"
                + "                    <tr>"
                + "                        <td height='40'></td>"
                + "                    </tr>"
                + "                </table>"
                + "            </div>"
                + "        </td>"
                + "    </tr>"
                + "</table>";
            return html;
        }
        /// <summary>
        /// Cuanta individual que se visualiza desde el sistema cuenta individual masivo
        /// </summary>
        /// <param name="obj"></param>
        /// <returns></returns>
        [AllowAnonymous]
        [HttpPost]
        public FileContentResult getctaindividualMasivo(RequestCuenta obj)
        {
            string json = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });

                DataBase db = new DataBase();
                CuentaIndividual objCuenta = JsonConvert.DeserializeObject<CuentaIndividual>(db.getctaindividualMasivo(obj));

                if (objCuenta.CABECERA.Count > 0)
                {
                    DocumentoCuentaIndividual cuenta = new DocumentoCuentaIndividual();
                    MemoryStream mstream = cuenta.crearCuentaIndividual(objCuenta.CABECERA[0], objCuenta.DETALLE, objCuenta.RESULTOTAL[0], objCuenta.APORTES,false);
                    return File(mstream.ToArray(), "application/pdf");
                }

            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJson(ex);
                ExceptionUtil.GrabarError(ex);
            }
            return File(new MemoryStream().ToArray(), "application/pdf");
        }


        [AllowAnonymous]
        [HttpPost]

        public FileContentResult GetInformeDesembolso(RequestInformeDesembolso obj)
        {
            string json = "";
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });

                DataBase db = new DataBase();
                List<InformeDesembolsoCab> objInformec = JsonConvert.DeserializeObject<List<InformeDesembolsoCab>>(db.getInformeDesembolsoCab(obj));
                List<InformeDesembolsoDet> objInformeb = JsonConvert.DeserializeObject<List<InformeDesembolsoDet>>(db.getInformeDesembolsoDet(obj));
                MemoryStream mstream = null;
                if (objInformec != null && objInformec.Count > 0 && objInformec[0].TIPDESEID.Equals("24")) {
                    DocumentoInformeDesembolsoChequeCD informe = new DocumentoInformeDesembolsoChequeCD();
                    mstream = informe.CrearInformeDesembolso(objInformec, objInformeb);
                }
                else
                {
                    DocumentoInformeDesembolso informe = new DocumentoInformeDesembolso();
                    mstream = informe.CrearInformeDesembolso(objInformec, objInformeb);
                }
                
                return File(mstream.ToArray(), "application/pdf");
                

            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJson(ex);
                ExceptionUtil.GrabarError(ex);
            }
            return File(new MemoryStream().ToArray(), "application/pdf");
        }

        [AllowAnonymous]
        [HttpPost]
        public FileContentResult getDetalleAportesNoPagados(RequestCuenta obj)
        {
            string json = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });

                DataBase db = new DataBase();
                CuentaIndividual objCuenta = JsonConvert.DeserializeObject<CuentaIndividual>(db.getctaindividual(obj));

                if (objCuenta.RESULTADO[0].SUCCESS == 1)
                {
                    DocumentoDetalleAportesNoPagados cuenta = new DocumentoDetalleAportesNoPagados();
                    if (objCuenta.NOAPORTES.Count > 0)
                    {
                        MemoryStream mstream = cuenta.crearDetalleAportesNoPagados(objCuenta.CABECERA[0], objCuenta.NOAPORTES, false);
                        return File(mstream.ToArray(), "application/pdf");
                    }
                }

            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJson(ex);
                ExceptionUtil.GrabarError(ex);
            }
            return File(new MemoryStream().ToArray(), "application/pdf");
        }

        /// <summary>
        /// Cuenta individual que es visualizado desde Operaciones en línea
        /// </summary>
        /// <param name="obj"></param>
        /// <returns></returns>
        [HttpPost]
        public JsonResult getCuentaIndividualxDocente(RequestCuenta obj)
        {
            string json = null;
            ResponseCuentaIndividual response = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });

                DataBase db = new DataBase();
                json = db.getctaindividual(obj);
                CuentaIndividual objCuenta = JsonConvert.DeserializeObject<CuentaIndividual>(json);

                response = new ResponseCuentaIndividual() {
                    resultado = objCuenta.RESULTADO[0].SUCCESS,
                    mensaje = objCuenta.RESULTADO[0].RESPONSE
                };
                
                if (objCuenta.RESULTADO[0].SUCCESS == 1)
                {
                    DocumentoCuentaIndividual cuenta = new DocumentoCuentaIndividual();
                    MemoryStream mstream = cuenta.crearCuentaIndividual(objCuenta.CABECERA[0], objCuenta.DETALLE, objCuenta.RESULTOTAL[0], objCuenta.APORTES, false);
                    byte[] data = mstream.ToArray();
                    response.data64 = Convert.ToBase64String(data);
                }

            }
            catch (Exception ex)
            {
                json = ExceptionUtil.ExceptionJson(ex);
                ExceptionUtil.GrabarError(ex);
                response = JsonConvert.DeserializeObject<ResponseCuentaIndividual>(json);

            }
            return Json(response);
        }
    }
}
