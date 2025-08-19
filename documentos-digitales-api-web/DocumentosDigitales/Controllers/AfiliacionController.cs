using DocumentosDigitales.Models;
using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.Configuration;
using System.Data;
using System.IO;
using System.Linq;
using System.Net.Http.Headers;
using System.Net.Http;
using System.Threading.Tasks;
using System.Web;
using System.Web.Mvc;
using DocumentosDigitales.Filter;
using iTextSharp.text.pdf.qrcode;

namespace DocumentosDigitales.Controllers
{
    [Authorization]
    public class AfiliacionController : Controller
    {
        readonly log4net.ILog log = log4net.LogManager.GetLogger(
           System.Reflection.MethodBase.GetCurrentMethod().DeclaringType
       );
        
        
        [HttpPost]
        public string reconocimientofacial(AsociadoRequest objaso)
        {
            string url_server = ConfigurationManager.AppSettings.Get("URL_SERVER");
            string url_server_bio = ConfigurationManager.AppSettings.Get("SERVICE_BIO");
           
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(objaso, Formatting.Indented));
                });

                // Validar que no exista solicitud de afiliacion biofacial creada.
                HttpClienteCustom httpClientcustom = new HttpClienteCustom();                
                string jsonVal = httpClientcustom.HttpCliente(url_server + "/Afiliacion/obtenerValidacionBio", objaso);
                List<ResponseData> list = JsonConvert.DeserializeObject<List<ResponseData>>(jsonVal);
                if (list.Count > 0 && list[0].ICONO == -1)
                {
                    MensajeVal msj = new MensajeVal();
                    msj.ICONO = 0;
                    msj.MENSAJE = "Error al obtener los datos del docente";
                    return JsonConvert.SerializeObject(msj, Formatting.Indented);
                }
                if (list.Count > 0 && list[0].TOKEN != null)
                {
                    MensajeVal msj = new MensajeVal();
                    msj.ICONO = 1;
                    msj.MENSAJE = "Ya generó los documentos de afiliación";
                    return JsonConvert.SerializeObject(msj, Formatting.Indented);
                }

                
                FacialResponse fac = null;

                if (ConfigurationManager.AppSettings.Get("PRODUCCION_BIO_FACIAL").Equals("S"))
                {
                    string url = url_server_bio + "/Reniec/VerificarIdentidadFacial";   
                    FacialRequest obj = new FacialRequest();
                    obj.nuDni = objaso.asodni;
                    obj.CORTAR = false;
                    obj.USUREG = objaso.USUREG;
                    obj.capturaFacial = objaso.capturaFacial;
                    obj.PROCESO = 1;
                    obj.CODARECARCONS = objaso.CODARECARCONS;
                    obj.UA = objaso.UA;
                    obj.DISPOSITIVO = objaso.DISPOSITIVO;
                    obj.MOBILE = objaso.MOBILE;
                    obj.PHONE = objaso.PHONE;
                    obj.TABLET = objaso.TABLET;
                    obj.OS = objaso.OS;
                    obj.USERAGENT = objaso.USERAGENT;
                    obj.LATITUDE = objaso.LATITUDE;
                    obj.LONGITUDE = objaso.LONGITUDE;
                    obj.CODAPLI = objaso.CODAPLI;
                    obj.CODOPCION = objaso.CODOPCION;

                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                    string json = "";
                    HttpClient httpClient = new HttpClient();
                    HttpRequestMessage requestMessage = new HttpRequestMessage(HttpMethod.Post, httpClient.BaseAddress);
                    requestMessage.Content = new StringContent(JsonConvert.SerializeObject(obj, Formatting.Indented), System.Text.Encoding.UTF8, "application/json");
                    requestMessage.Content.Headers.ContentType = new MediaTypeHeaderValue("application/json");

                    HttpResponseMessage responseMessage = httpClient.PostAsync(url, requestMessage.Content).Result;
                    responseMessage.EnsureSuccessStatusCode();
                    json = responseMessage.Content.ReadAsStringAsync().Result;
                    responseMessage.Dispose();
                    httpClient.Dispose();
                    fac = JsonConvert.DeserializeObject<FacialResponse>(json);
                }
                else
                {
                    fac = new FacialResponse();
                    fac.IDENTIFICACION = true;
                    fac.CODBIOFACIAL = 810.0M;
                    fac.FECREG = "23/10/2020 11:00:11";
                    fac.TOKEN = "Y7YI1XPK04P4I$P$PXPP7";
                }

                if (fac != null && fac.ICONO == 0)
                {
                    Mensaje msjObj = new Mensaje();
                    msjObj.ICONO = 0;
                    msjObj.MENSAJE = fac.MENSAJE;
                    return JsonConvert.SerializeObject(msjObj, Formatting.Indented);
                }

                //obtener parametros maximo nro de intentos
                HttpClienteCustom httpCliente = new HttpClienteCustom();
                string json_max = httpCliente.HttpCliente(url_server + "/Afiliacion/obtieneMaxNroIntentos", null);
                DataTable dt = JsonConvert.DeserializeObject<DataTable>(json_max);
                int parametro = Convert.ToInt32(dt.Rows[0]["CANINTFAC"]);

                if (fac != null && fac.IDENTIFICACION)
                {
                    int nroIntento = guardarIntento(objaso);
                    byte[] bytes_foto = null;

                    try
                    {
                        string url_obtener_foto = url_server_bio + "/Reniec/ObtenerFotoReniec";
                        HttpClient httpClientx = new HttpClient();
                        HttpRequestMessage requestMessagex = new HttpRequestMessage(HttpMethod.Post, httpClientx.BaseAddress);
                        requestMessagex.Content = new StringContent(JsonConvert.SerializeObject(fac, Formatting.Indented), System.Text.Encoding.UTF8, "application/json");
                        requestMessagex.Content.Headers.ContentType = new MediaTypeHeaderValue("application/json");

                        HttpResponseMessage responseMessagex = httpClientx.PostAsync(url_obtener_foto, requestMessagex.Content).Result;
                        responseMessagex.EnsureSuccessStatusCode();
                        Stream strean = responseMessagex.Content.ReadAsStreamAsync().Result;
                        MemoryStream _ms = new MemoryStream();
                        strean.CopyTo(_ms);
                        strean.Close();
                        responseMessagex.Dispose();
                        httpClientx.Dispose();
                        if (_ms.ToArray().Length > 0)
                        {
                            bytes_foto = _ms.ToArray();
                            iTextSharp.text.Image image = iTextSharp.text.Image.GetInstance(bytes_foto);
                        }
                    }
                    catch (Exception ex)
                    {
                        bytes_foto = null;
                    }
                    if (bytes_foto == null)
                    {
                        Mensaje msj = new Mensaje();
                        msj.MENSAJE = "PROBLEMAS AL OBTENER LA FOTO";
                        msj.ICONO = 0;
                        return JsonConvert.SerializeObject(msj, Formatting.Indented);
                    }


                    //obtener datos del docente
                    httpCliente = new HttpClienteCustom();
                    objaso.dni = objaso.asodni;
                    string jsonList = httpCliente.HttpCliente(url_server + "/Afiliacion/obtenerAsociado", objaso);
                    List<AsociadoRequest> aso = JsonConvert.DeserializeObject<List<AsociadoRequest>>(jsonList);

                    PrevisionEntity entity = new PrevisionEntity();
                    entity.FOTO = bytes_foto;
                    entity.TOKEN = fac.TOKEN;
                    entity.FECREG_FIRMA_BIO = fac.FECREG;
                    entity.INDENTIFIACION = fac.IDENTIFICACION;
                    entity.ASOAPEPAT = aso[0].asoapepatdni;
                    entity.ASOAPEMAT = aso[0].asoapematdni;
                    entity.ASOAPENOM = aso[0].asonomdni;
                    entity.ASODNI = aso[0].asodni;
                    entity.UGEL = aso[0].ugel;
                    entity.DIRREG = aso[0].dirreg;
                    entity.ASODIR = aso[0].asodir;
                    entity.DPTO = aso[0].dpto;
                    entity.PROVINCIA = aso[0].provincia;
                    entity.DISTRITO = aso[0].distrito;
                    entity.ASOTELF1 = aso[0].asotelf1;
                    entity.ASOTELF2 = aso[0].asotelf2;
                    entity.CELULAR = aso[0].celular;
                    entity.CORREO = aso[0].correo;
                    entity.NOMCENEDU = aso[0].nomcenedu;
                    entity.ASOFRESNOM = aso[0].asofresnom;
                    entity.ASORESNOM = aso[0].asoresnom;
                    entity.ASOANIORESNOM = aso[0].ASOANIORESNOM;
                    entity.DESREFVIV = aso[0].DESREFVIV;
                    entity.LPDP = aso[0].AFI_LPDP;
                    entity.FIRMADIGITAL = "SI";


                    //obtener documentos                 

                    DocumentoPrevisionAutorizacionDescuento documentoAuto = new DocumentoPrevisionAutorizacionDescuento();
                    MemoryStream menStreamAutoDesc = documentoAuto.crearAutorizacionDescuentoPdf(entity, entity.FIRMADIGITAL);


                    DocumentoPrevisionDeclaracionAsociadoV3 DeclaAut = new DocumentoPrevisionDeclaracionAsociadoV3();
                    MemoryStream memStreamDeclaracion = DeclaAut.crearDeclaracionAsociadoPdf(entity, entity.FIRMADIGITAL);

                    var content = new MultipartFormDataContent();
                    var values = new[]{
                        new KeyValuePair<string, string>("dni", objaso.asodni),
                        new KeyValuePair<string, string>("codigofacial", fac.CODBIOFACIAL.ToString()),
                        new KeyValuePair<string, string>("token", fac.TOKEN),
                        new KeyValuePair<string, string>("nombre_archivo_pdf", "CartaAutorizacion.pdf"),
                        new KeyValuePair<string, string>("nombre_archivo_pdf2", "DeclaracionAso.pdf"),
                        new KeyValuePair<string, string>("nombre_archivo_pdf4", "LPDP.pdf")

                    };
                    foreach (var keyValuePair in values)
                    {
                        content.Add(new StringContent(keyValuePair.Value), keyValuePair.Key);
                    }


                    HttpContent fileContent = new ByteArrayContent(menStreamAutoDesc.ToArray());
                    fileContent.Headers.ContentDisposition = new System.Net.Http.Headers.ContentDispositionHeaderValue("attachment") { Name = "file_pdf", FileName = "archivopdf.pdf" };
                    content.Add(fileContent);

                    fileContent = new ByteArrayContent(memStreamDeclaracion.ToArray());
                    fileContent.Headers.ContentDisposition = new System.Net.Http.Headers.ContentDispositionHeaderValue("attachment") { Name = "decla1_pdf", FileName = "archivopdf.pdf" };
                    content.Add(fileContent);



                    using (HttpClient httpClient = new HttpClient())
                    {
                        string urlpag = url_server + "/Afiliacion/grabarsolicitudafiliacionBioFacial";
                        HttpResponseMessage responseMessagei = httpClient.PostAsync(urlpag, content).Result;
                        responseMessagei.EnsureSuccessStatusCode();
                        string responJsonText = responseMessagei.Content.ReadAsStringAsync().Result;
                        responseMessagei.Dispose();
                        httpClient.Dispose();
                        return responJsonText;
                    }
                }
                else
                {
                    //Identificacion es false y reniec no validó la imagen (Contabiliza un intento)
                    int intentos = parametro - guardarIntento(objaso);
                    string strin_intento = "";
                    if (intentos == 1)
                        strin_intento = intentos + " INTENTO";
                    else
                        strin_intento = intentos + " INTENTOS";

                    MensajeAfi msj = new MensajeAfi();
                    msj.MENSAJE = "IDENTIFICACIÓN INCORRECTA, TE QUEDA " + strin_intento;
                    msj.ICONO = 0;
                    msj.INTENTOFALTANTE = intentos;
                    return JsonConvert.SerializeObject(msj, Formatting.Indented);   
                }
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                return ExceptionUtil.ExceptionJson(ex);
            }

        }

        public int guardarIntento(AsociadoRequest obj)
        {
            string url_server = ConfigurationManager.AppSettings.Get("URL_SERVER");
            string json = "";
            int intento;

            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                HttpClienteCustom httpCliente = new HttpClienteCustom();
                json = httpCliente.HttpCliente(url_server + "/Afiliacion/guardarIntento", obj);
                MensajeAfi msj = JsonConvert.DeserializeObject<MensajeAfi>(json);
                intento = Convert.ToInt32(msj.INTENTO);

            }
            catch (Exception ex)
            {
                throw ex;
            }

            return intento;
        }
    }
}