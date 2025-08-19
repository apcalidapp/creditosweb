using DocumentosDigitalesService.Filter;
using DocumentosDigitalesService.Models;
using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Security.Policy;
using System.Web;
using System.Web.Mvc;

namespace DocumentosDigitalesService.Controllers
{
    [Authorization]
    public class TokenController : Controller
    {
        [HttpPost]
        public string obtenerToken(Token obj)
        {
            string json = null;
            try
            {
                DataBase db = new DataBase();
                DataTable dt = db.obtenerToken(obj);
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
        public string obtenerUrlService(Token obj)
        {
            string json = null;
            try
            {
                DataBase db = new DataBase();
                DataTable dt = db.obtenerUrlServicio(obj);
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
        public string obtenerAsociado(Token obj)
        {
            string json = null;
            try
            {
                DataBase db = new DataBase();
                DataTable dt = db.obtenerAsociado(obj);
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
        public string ObtenerDatosToken(Token obj)
        {
            string json = null;
            try
            {
                DataBase db = new DataBase();
                DataTable dt = db.getDatosToken(obj);
                if (dt != null && dt.Rows.Count > 0)
                {
                    json = JsonConvert.SerializeObject(dt, Formatting.Indented);
                }
                else
                {
                    MensajeDeprecated mensaje = new MensajeDeprecated();
                    mensaje.icono = 0;
                    mensaje.mensaje = "No hay datos para mostrar";
                    mensaje.success = false;
                    json = JsonConvert.SerializeObject(dt, Formatting.Indented);
                }
            }
            catch (Exception ex)
            {
                string error = ex.Message.Replace("'", "").Replace("\n", "").Replace("\t", "").Replace("\r", "");
                MensajeDeprecated mensaje = new MensajeDeprecated();
                mensaje.icono = 0;
                mensaje.mensaje = error;
                mensaje.success = false;
                json = JsonConvert.SerializeObject(mensaje, Formatting.Indented);
            }
            return json;
        }

        [HttpPost]
        public string EnviarTokenCorreoAfiliacionesRegularizar(EnviarTokenCorreo obj) 
        {
            string json = "";
            try
            {
                string plantilla = getHtmlLink_Regularizar();
                plantilla = plantilla.Replace("[DOCENTE]", obj.docente);
                plantilla = plantilla.Replace("[LINK_TOKEN]", obj.link);
                plantilla = plantilla.Replace("[CELULAR]", obj.celular);
                plantilla = plantilla.Replace("[MENSAJE]", "Gracias por la confianza depositada en Derrama Magisterial. Digitaliza tus documentos de afiliación  y acede a nuestros servicios. Valida tu información de forma rápida y segura a través de la firma electrónica.");


                List<string> para = new List<string>();
                para.Add(obj.correo);
                EmailType typeemail = new EmailType();
                typeemail.Asunto = "SERVICIO DE FIRMA ELECTRÓNICA";
                typeemail.De = "beneficios@derrama.org.pe";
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

        [NonAction]
        private string getHtmlLink_Regularizar()
        {
            string html = "<table bgcolor='#E5E5E5' border='0' cellpadding='0' cellspacing='0' width='100%'>																																														    " +
"    <tr>                                                                                                                                                                                                                                                                                               " +
"        <td align='center'>                                                                                                                                                                                                                                                                            " +
"            <div align='center'>                                                                                                                                                                                                                                                                       " +
"                <table bgcolor='#ffffff' border='0' cellpadding='0' cellspacing='0' width='670'>                                                                                                                                                                                                       " +
"                    <tr>                                                                                                                                                                                                                                                                               " +
"                        <td align='center'>                                                                                                                                                                                                                                                            " +
"                            <div align='center'>                                                                                                                                                                                                                                                       " +
"                                <table border='0' cellpadding='0' cellspacing='0' width='93%'>                                                                                                                                                                                                         " +
"                                    <tr><td><img src='http://web.derrama.org.pe/dm-movil/img/logderrama.png' height='60' width='350' alt='DERRAMA MAGISTERIAL' border='0'></td></tr>                                                                                                                   " +
"                                </table>                                                                                                                                                                                                                                                               " +
"                            </div>                                                                                                                                                                                                                                                                     " +
"                        </td>                                                                                                                                                                                                                                                                          " +
"                    </tr>                                                                                                                                                                                                                                                                              " +
"					<tr>                                                                                                                                                                                                                                                                                " +
"                        <td height='20'></td>                                                                                                                                                                                                                                                          " +
"                    </tr>                                                                                                                                                                                                                                                                              " +
"					<tr>                                                                                                                                                                                                                                                                                " +
"                        <td align='center'>                                                                                                                                                                                                                                                            " +
"                            <div align='center'>                                                                                                                                                                                                                                                       " +
"                                <table border='0' cellpadding='0' cellspacing='0' width='93%'>                                                                                                                                                                                                         " +
"                                    <tr><td><img src='https://repositorio.derrama.org.pe/afiliacion/Afiliacion_imagen.jpg' alt='DERRAMA MAGISTERIAL' border='0' style='border-top-left-radius: 15px;;border-top-right-radius: 15px;'></td></tr>                                                        " +
"                                </table>                                                                                                                                                                                                                                                               " +
"                            </div>                                                                                                                                                                                                                                                                     " +
"                        </td>                                                                                                                                                                                                                                                                          " +
"                    </tr>                                                                                                                                                                                                                                                                              " +
"                    <tr>                                                                                                                                                                                                                                                                               " +
"                        <td align='center'>                                                                                                                                                                                                                                                            " +
"                            <div align='center'>                                                                                                                                                                                                                                                       " +
"                                <table border='0' cellpadding='2' cellspacing='2' width='90%'>                                                                                                                                                                                                         " +
"                                    <tr>                                                                                                                                                                                                                                                               " +
"                                        <td height='20'></td>                                                                                                                                                                                                                                          " +
"                                    </tr>                                                                                                                                                                                                                                                              " +
"                                    <tr>                                                                                                                                                                                                                                                               " +
"                                        <td>                                                                                                                                                                                                                                                           " +
"                                            <p align='justify' style='color:#666666; font-size:14px; font-family:Helvetica,Arial,sans-serif'>                                                                                                                                                          " +
"                                                Maestro (a). <b>[DOCENTE]</b>                                                                                                                                                                                                                          " +
"                                            </p>                                                                                                                                                                                                                                                       " +
"                                            <br />                                                                                                                                                                                                                                                     " +
"                                            <span style='color: rgb(102, 102, 102); font-size: 14px; font-family: Helvetica, Arial, sans-serif, serif, EmojiFont;'>[MENSAJE]                                                                                                                           " +
"                                            </span><br/><br/>                                                                                                                                                                                                                                          " +
"                                            <table align='center' border='0' cellpadding='0' cellspacing='0' style='background-color:#3272E6;border-radius:6px; border-collapse:separate!important '>                                                                                                                 " +
"                                               <tbody><tr>                                                                                                                                                                                                                                             " +
"                                                   <td align='center' valign='middle' style='color:#ffffff;font-family:Helvetica,Arial,sans-serif;font-size:14px;font-weight:100;line-height:100%;letter-spacing:1px;padding-right:35px;padding-bottom:15px;padding-left:35px;padding-top:15px;'>      " +
"                                                       <a href='[LINK_TOKEN]' style='color:#fff;text-decoration:none' target='_blank'>FIRMA ELECTRÓNICA                                                                                                                                                " +
"                                                           </a>                                                                                                                                                                                                                                        " +
"                                                   </td>                                                                                                                                                                                                                                               " +
"                                                   </tr>                                                                                                                                                                                                                                               " +
"                                               </tbody>                                                                                                                                                                                                                                                " +
"                                           </table>                                                                                                                                                                                                                                                    " +
"                                        </td>                                                                                                                                                                                                                                                          " +
"                                    </tr>                                                                                                                                                                                                                                                              " +
"                                    <tr><td style='height:20px'</td></tr>                                                                                                                                                                                                                              " +
"									<tr>                                                                                                                                                                                                                                                                " +
"                                        <td align='left'>                                                                                                                                                                                                                                              " +
"                                            <p style='color: rgb(102, 102, 102); font-size: 14px; font-family: Helvetica, Arial, sans-serif, serif, EmojiFont;'>La confirmación del registro se realizará mediante SMS a tu celular [CELULAR].                                                         " +
"                                            </p>                                                                                                                                                                                                                                                       " +
"											<p style='color: rgb(102, 102, 102); font-size: 14px; font-family: Helvetica, Arial, sans-serif, serif, EmojiFont;'>Al concluir recibirás un correo electrónico con los siguientes documentos digitales:                                                    " +
"                                            </p>                                                                                                                                                                                                                                                       " +
"											<ul >                                                                                                                                                                                                                                                       " +
"												<li style='color: rgb(102, 102, 102); font-size: 14px; font-family: Helvetica, Arial, sans-serif, serif, EmojiFont;'> Declaración de Asociado.</li>                                                                                                     " +
"												<li style='color: rgb(102, 102, 102); font-size: 14px; font-family: Helvetica, Arial, sans-serif, serif, EmojiFont;'> Carta de Autorización de Descuento de Aportes. </li>                                                                              " +
"											</ul>                                                                                                                                                                                                                                                       " +
"											<p style='color: rgb(102, 102, 102); font-size: 14px; font-family: Helvetica, Arial, sans-serif, serif, EmojiFont;'>En caso alguna consulta comunícate al 01 2190200 anexo 101828, 101805 o al número de celular 947629870.                                 " +
"                                            </p>                                                                                                                                                                                                                                                       " +
"											</br>                                                                                                                                                                                                                                                       " +
"											<p style='color: rgb(102, 102, 102); font-size: 14px; font-family: Helvetica, Arial, sans-serif, serif, EmojiFont;'>Atentamente                                                                                                                             " +
"                                            </p>                                                                                                                                                                                                                                                       " +
"                                        </td>                                                                                                                                                                                                                                                          " +
"                                    </tr>                                                                                                                                                                                                                                                              " +
"																	                                                                                                                                                                                                                                    " +
"									<tr><td style='height:20px'</td></tr>									                                                                                                                                                                                            " +
"                                    <tr>                                                                                                                                                                                                                                                               " +
"                                        <td align='left'>                                                                                                                                                                                                                                              " +
"                                            <span style='color: rgb(102, 102, 102); font-size: 14px; font-family: Helvetica, Arial, sans-serif, serif, EmojiFont;'><b>Unidad de Previsión Social</b>                                                                                                   " +
"                                            </span>                                                                                                                                                                                                                                                    " +
"                                        </td>                                                                                                                                                                                                                                                          " +
"                                    </tr>                                                                                                                                                                                                                                                              " +
"                                    <tr>                                                                                                                                                                                                                                                               " +
"                                        <td align='left'>                                                                                                                                                                                                                                              " +
"                                            <span style='color:#666666; font-size: 14px; font-family: Helvetica, Arial, sans-serif, serif, EmojiFont;'><b>Derrama Magisterial</b>                                                                                                                      " +
"                                            </span>                                                                                                                                                                                                                                                    " +
"                                        </td>                                                                                                                                                                                                                                                          " +
"                                    </tr>                                                                                                                                                                                                                                                              " +
"                                </table>                                                                                                                                                                                                                                                               " +
"                            </div>                                                                                                                                                                                                                                                                     " +
"                        </td>                                                                                                                                                                                                                                                                          " +
"                    </tr>                                                                                                                                                                                                                                                                              " +
"                    <tr>                                                                                                                                                                                                                                                                               " +
"                        <td height='40'></td>                                                                                                                                                                                                                                                          " +
"                    </tr>                                                                                                                                                                                                                                                                              " +
"                </table>                                                                                                                                                                                                                                                                               " +
"            </div>                                                                                                                                                                                                                                                                                     " +
"        </td>                                                                                                                                                                                                                                                                                          " +
"    </tr>                                                                                                                                                                                                                                                                                              " +
"</table>                                                                                                                                                                                                                                                                                               ";
            return html;
        }

        [HttpPost]
        public string EnviarTokenCorreoInteresAfiliacion(EnviarTokenCorreo obj)
        {
            string json = "";
            try
            {
                string plantilla = getHtmlLink();
                plantilla = plantilla.Replace("[DOCENTE]", obj.docente);
                plantilla = plantilla.Replace("[LINK_TOKEN]", obj.link);
                plantilla = plantilla.Replace("[MENSAJE]", "Felicitaciones por tu interés en Afiliarte a Derrama Magisterial, para culminar el proceso deberás realizar tu firma electrónica mediante reconocimiento facial.");


                List<string> para = new List<string>();
                para.Add(obj.correo);
                EmailType typeemail = new EmailType();
                typeemail.Asunto = "SERVICIO DE FIRMA ELECTRÓNICA";
                typeemail.De = "beneficios@derrama.org.pe";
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

        [NonAction]
        private string getHtmlLink()
        {
            string html = "<table bgcolor='#E5E5E5' border='0' cellpadding='0' cellspacing='0' width='100%'>" +
"    <tr>" +
"        <td align='center'>" +
"            <div align='center'>" +
"                <table bgcolor='#ffffff' border='0' cellpadding='0' cellspacing='0' width='670'>" +
"                    <tr>" +
"                        <td align='center'>" +
"                            <div align='center'>" +
"                                <table border='0' cellpadding='0' cellspacing='0' width='93%'>" +
"                                    <tr><td><img src='http://web.derrama.org.pe/dm-movil/img/logderrama.png' height='60' width='350' alt='DERRAMA MAGISTERIAL' border='0'></td></tr>" +
"                                </table>" +
"                            </div>" +
"                        </td>" +
"                    </tr>" +
"                    <tr>" +
"                        <td align='center'>" +
"                            <div align='center'>" +
"                                <table border='0' cellpadding='2' cellspacing='2' width='90%'>" +
"                                    <tr>" +
"                                        <td height='20'></td>" +
"                                    </tr>" +
"                                    <tr>" +
"                                        <td>" +
"                                            <p align='justify' style='color:#666666; font-size:14px; font-family:Helvetica,Arial,sans-serif'>" +
"                                                Maestro (a). <b>[DOCENTE]</b>" +
"                                            </p>" +
"                                            <br />" +
"                                            <span style='color: rgb(102, 102, 102); font-size: 14px; font-family: Helvetica, Arial, sans-serif, serif, EmojiFont;'>[MENSAJE]" +
"                                            </span><br/><br/>" +
"                                            <table border='0' cellpadding='0' cellspacing='0' style='background-color:#3272E6;border-radius:6px; border-collapse:separate!important '>" +
"                                               <tbody><tr>" +
"                                                   <td align='center' valign='middle' style='color:#ffffff;font-family:Helvetica,Arial,sans-serif;font-size:14px;font-weight:100;line-height:100%;letter-spacing:1px;padding-right:35px;padding-bottom:15px;padding-left:35px;padding-top:15px;'>" +
"                                                       <a href='[LINK_TOKEN]' style='color:#fff;text-decoration:none' target='_blank'>FIRMA ELECTRÓNICA" +
"                                                           </a> " +
"                                                   </td>" +
"                                                   </tr>" +
"                                               </tbody>" +
"                                           </table>" +
"                                        </td>" +
"                                    </tr>" +
"                                    <tr><td style='height:20px'</td></tr>" +
"                                    <tr>" +
"                                        <td align='left'>" +
"                                            <span style='color: rgb(102, 102, 102); font-size: 14px; font-family: Helvetica, Arial, sans-serif, serif, EmojiFont;'><b>Unidad de Previsión Social</b>" +
"                                            </span>" +
"                                        </td>" +
"                                    </tr>" +
"                                    <tr>" +
"                                        <td align='left'>" +
"                                            <span style='color:#666666; font-size: 14px; font-family: Helvetica, Arial, sans-serif, serif, EmojiFont;'><b>Derrama Magisterial</b>" +
"                                            </span>" +
"                                        </td>" +
"                                    </tr>" +
"                                </table>" +
"                            </div>" +
"                        </td>" +
"                    </tr>" +
"                    <tr>" +
"                        <td height='40'></td>" +
"                    </tr>" +
"                </table>" +
"            </div>" +
"        </td>" +
"    </tr>" +
"</table>";
            return html;
        }
    }
}
