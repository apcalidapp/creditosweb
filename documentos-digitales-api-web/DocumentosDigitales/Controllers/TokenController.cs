using DocumentosDigitales.Filter;
using DocumentosDigitales.Models;
using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.Net.Http;
using System.Threading.Tasks;
using System.Web.Mvc;

namespace DocumentosDigitales.Controllers
{
    [Authorization]
    public class TokenController : Controller
    {
        readonly log4net.ILog log = log4net.LogManager.GetLogger(
            System.Reflection.MethodBase.GetCurrentMethod().DeclaringType
        );
        //PETICION DE TOKEN
        [HttpPost]
        public string enviarToken()
        {
            int token = 0;
            string url = null;
            List<Asociado> list = null;
            Token objToken = new Token();

            string asodni = null;
            string codarea = null;
            string codproducto = null;
            string user = null;
            string correo = null;
            string celular = null;
            string canal = null;
            decimal codlead = -1;

            Task.Run(() =>
            {
                log.Info("asodni="+ObjectUtil.GetStringOrNull(Request.Params["asodni"]));
                log.Info("codarea=" + ObjectUtil.GetStringOrNull(Request.Params["codarea"]));
                log.Info("codproducto=" + ObjectUtil.GetStringOrNull(Request.Params["codproducto"]));
                log.Info("user=" + ObjectUtil.GetStringOrNull(Request.Params["user"]));
                log.Info("correo=" + ObjectUtil.GetStringOrNull(Request.Params["correo"]));
                log.Info("canal=" + ObjectUtil.GetStringOrNull(Request.Params["canal"]));
                log.Info("codlead=" + ObjectUtil.GetStringOrNull(Request.Params["codlead"]));
            });

            if (Request.Params["asodni"] != null)
            {
                asodni = Request.Params["asodni"].ToString();
            }
            if (Request.Params["codarea"] != null)
            {
                codarea = Request.Params["codarea"].ToString();
            }
            if (Request.Params["codproducto"] != null)
            {
                codproducto = Request.Params["codproducto"].ToString();
            }
            if (Request.Params["user"] != null)
            {
                user = Request.Params["user"].ToString();
            }
            if (Request.Params["correo"] != null)
            {
                correo = Request.Params["correo"].ToString();
            }
            if (Request.Params["celular"] != null)
            {
                celular = Request.Params["celular"].ToString();
            }
            if (Request.Params["canal"] != null)
            {
                canal = Request.Params["canal"].ToString();
            }
            if (Request.Params["codlead"] != null)
            {
                codlead = Decimal.Parse(Request.Params["codlead"].ToString());
            }
            string json = null;
            try
            {
                HttpClienteCustom httpcliente = new HttpClienteCustom();
                //obtener datos
                objToken.ASODNI = asodni;
                objToken.CODAREA = codarea;
                objToken.CODPRODUCTO = codproducto;
                objToken.USER = user;
                objToken.CELULAR = celular;
                objToken.CORREO = correo;
                objToken.CANAL = canal;
                objToken.CODLEAD = codlead;

                string json_token = httpcliente.HttpCliente(Constantes.URL_OBTENER_TOKEN, objToken);
                List<Token> t = JsonConvert.DeserializeObject<List<Token>>(json_token);
                if (t != null && t.Count > 0)
                {
                    token = Convert.ToInt32(t[0].TOKEN);
                }

                objToken.TOKEN = token;
                string json_url = httpcliente.HttpCliente(Constantes.URL_OBTENER_URL_SERVICE, objToken);
                List<Documentos> documentos = JsonConvert.DeserializeObject<List<Documentos>>(json_url);
                if(documentos!=null && documentos.Count > 0)
                {
                    url = documentos[0].URL_SER_FIRMA;
                }

                string json_asociado = httpcliente.HttpCliente(Constantes.URL_OBTENER_ASOCIADO, objToken);
                list = JsonConvert.DeserializeObject<List<Asociado>>(json_asociado);

                //Enviar token y url por Correo y SMS 
                if (token > 0 & url != null & list != null & list.Count > 0 && celular != null)
                {
                    //SMS
                    try
                    {
                        using (HttpClient httpClientx = new HttpClient())
                        {
                            //Celular 1 
                            if (!celular.Equals(""))
                            {
                                string nombre = list[0].asonomdni;
                                if (nombre.Trim().IndexOf(" ") > 0)
                                {
                                    nombre = nombre.Substring(0, nombre.IndexOf(" "));
                                }
                                string sms = "Maestra(o) " + nombre + ". ingrese a la la pagina " + url + "/" + token + " para realizar la firma electronica";

                                if (sms.Length > 160)
                                {
                                    sms = sms.Substring(0, 160);
                                }
                                FormUrlEncodedContent encodedContentc = new FormUrlEncodedContent(new[]{
                                            new KeyValuePair<string, string>("celular", celular),
                                            new KeyValuePair<string, string>("mensaje", sms)
                                        });
                                var responseMessagex = httpClientx.PostAsync(Constantes.SERVER_SMS, encodedContentc).Result;
                                responseMessagex.EnsureSuccessStatusCode();
                                string responJsonTextx = responseMessagex.Content.ReadAsStringAsync().Result;
                                responseMessagex.Dispose();
                                httpClientx.Dispose();
                            }
                        }
                    }
                    catch (Exception ex) { ExceptionUtil.GrabarError(ex); }
                }

                if (token > 0 & url != null & list != null & list.Count > 0 && correo != null)
                {
                    //CORREO
                    try
                    {
                        if (!correo.Equals("") && codproducto != null && codproducto.Equals("AFILIACIONES-REGULARIZAR"))
                        {
                            Task.Run(() =>
                            {
                                EnviarTokenCorreo objCorreo = new EnviarTokenCorreo()
                                {
                                    docente = (list[0].asonomdni + " " + list[0].asoapepatdni + " " + list[0].asoapematdni),
                                    link = url + "/" + token,
                                    celular = celular,
                                    correo = correo
                                };
                                HttpClienteCustom httpClient = new HttpClienteCustom();
                                httpClient.HttpCliente(Constantes.URL_ENVIAR_CORREO_AFILICACION_REGULARIZAR, objCorreo, null);
                            });
                        }
                        else
                        {
                            Task.Run(() =>
                            {
                                EnviarTokenCorreo objCorreo = new EnviarTokenCorreo()
                                {
                                    docente = (list[0].asonomdni + " " + list[0].asoapepatdni + " " + list[0].asoapematdni),
                                    link = url + "/" + token,
                                    correo = correo
                                };
                                HttpClienteCustom httpClient = new HttpClienteCustom();
                                httpClient.HttpCliente(Constantes.URL_ENVIAR_CORREO_INTERES_AFILICACION, objCorreo, null);
                            });
                        }
                    }
                    catch (Exception ex) {
                        ExceptionUtil.GrabarError(ex);
                    }
                }

                objToken.ICONO = 1;
                objToken.MENSAJE="Se envió el token al correo y celular registrados para que pueda realizar la firma electrónica.";
                json= JsonConvert.SerializeObject(objToken, Formatting.Indented);
            }
            catch (Exception ex)
            {
                json=ExceptionUtil.ExceptionJson(ex);
                ExceptionUtil.GrabarError(ex);
            }
            return json;
        }

        private string getHtml()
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
"                                        </td>" +
"                                    </tr>" +
"                                    <tr>" +
"                                        <td align='justify'>" +
"                                            <span style='color: rgb(102, 102, 102); font-size: 14px; font-family: Helvetica, Arial, sans-serif, serif, EmojiFont;'>[MENSAJE]" +
"                                            </span>" +
"                                        </td>" +
"                                    </tr>" +
"                                    <tr><td style='height:20px'</td></tr>" +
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
"                                            <table border='0' cellpadding='0' cellspacing='0' style='background-color:#3272E6;border-radius:6px; border-collapse:separate!important '>"+
"                                               <tbody><tr>"+
"                                                   <td align='center' valign='middle' style='color:#ffffff;font-family:Helvetica,Arial,sans-serif;font-size:14px;font-weight:100;line-height:100%;letter-spacing:1px;padding-right:35px;padding-bottom:15px;padding-left:35px;padding-top:15px;'>"+
"                                                       <a href='[LINK_TOKEN]' style='color:#fff;text-decoration:none' target='_blank'>FIRMA ELECTRÓNICA"+
"                                                           </a> "+
"                                                   </td>"+
"                                                   </tr>"+
"                                               </tbody>"+
"                                           </table>"+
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

    }
}
