using DocumentosDigitales.Models;
using iTextSharp.text.pdf;
using iTextSharp.text;
using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.Configuration;
using System.IO;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Web.Mvc;
using DocumentosDigitales.Filter;
using System.Threading.Tasks;

namespace DocumentosDigitales.Controllers
{
    [Authorization]
    public class DocumentosPrevisionController : Controller
    {
        readonly log4net.ILog log = log4net.LogManager.GetLogger(
            System.Reflection.MethodBase.GetCurrentMethod().DeclaringType
        );
        [HttpPost]
        public FileContentResult autoDscto(PrevisionEntity obj)
        {
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                DocumentoPrevisionAutorizacionDescuento documento = new DocumentoPrevisionAutorizacionDescuento();
                MemoryStream ms = documento.crearAutorizacionDescuentoPdf(obj, obj.FIRMADIGITAL);
                byte[] barray = ms.ToArray();
                return File(barray, "application/pdf", "archivo.pdf");
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                return null;
            }
        }

        [HttpPost]
        public FileContentResult declaAsociado(PrevisionEntity obj)
        {
            byte[] barray = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });

                DocumentoPrevisionDeclaracionAsociadoV3 documento = new DocumentoPrevisionDeclaracionAsociadoV3();
                MemoryStream ms = documento.crearDeclaracionAsociadoPdf(obj, obj.FIRMADIGITAL);
                barray = ms.ToArray();
                return File(barray, "application/pdf", "archivo.pdf");
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                return null;
            }
        }

        [HttpGet]
        public void getDeclaAsociado_fill(RequestAsociado obj)
        {
            MemoryStream ms = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                HttpClienteCustom clientecustom = new HttpClienteCustom();
                string json_apo201 = clientecustom.HttpCliente(Constantes.URL_OBTENER_ASOCIADO, obj);
                List<PrevisionEntity> List = JsonConvert.DeserializeObject<List<PrevisionEntity>>(json_apo201);
                PrevisionEntity prevision = new PrevisionEntity();
                prevision = List[0];
                prevision.PROVINCIA = prevision.PROV;
                prevision.DISTRITO = prevision.DISTR;
                prevision.DESREFVIV = prevision.ASODIR_REFERENCIA;
                prevision.CELULAR = prevision.TELEFONO_CELULAR;
                prevision.ASOAPENOM = prevision.ASONOMBRES;

                DocumentoPrevisionDeclaracionAsociadoV3 documento = new DocumentoPrevisionDeclaracionAsociadoV3();
                ms = documento.crearDeclaracionAsociadoPdf(prevision, "NO");

                Response.Clear();
                Response.ContentType = "application/pdf";
                Response.AddHeader("Content-Disposition", string.Format("inline;filename={0}", "DeclaracionAsociado.pdf"));
                Response.BinaryWrite(ms.ToArray());
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
            }
        }

        [HttpPost]
        public FileContentResult EECC_detalle(PrevisionEntity obj)
        {
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                //obtener cabecera 
                HttpClienteCustom httpcliente = new HttpClienteCustom();
                PrevisionEECCEntity entity = new PrevisionEECCEntity();
                string json_cab = httpcliente.HttpCliente(Constantes.URL_GET_EECC_DETALLE_CAB, obj);
                List<PrevisionEECCEntity> list = JsonConvert.DeserializeObject<List<PrevisionEECCEntity>>(json_cab);
                entity = list[0];

                //obtener detalle
                httpcliente = new HttpClienteCustom();
                obj.ASOFRESNOM = entity.ASOFRESNOM;
                obj.ASOFRESCESE = entity.ASOFRESCESE;
                obj.PVSLBENNR = entity.PVSLBENNR;

                string json_det = httpcliente.HttpCliente(Constantes.URL_GET_EECC_DETALLE_DET, obj);
                List<PrevisionEECCEntityDetalle> listDet = JsonConvert.DeserializeObject<List<PrevisionEECCEntityDetalle>>(json_det);

                DocumentoPrevisionEECCDetalle documento = new DocumentoPrevisionEECCDetalle();
                MemoryStream ms = documento.crearEECCDetalle_Pdf(entity, listDet, obj.encriptado);
                byte[] barray = ms.ToArray();
                return File(barray, "application/pdf", "archivo.pdf");
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                return null;
            }
        }

        [HttpPost]
        public string generarSolicitudAfiliacion(RequestSolicitud obj)
        {            
            string URL_SERVER = ConfigurationManager.AppSettings.Get("URL_SERVER");
            Mensaje respuesta = new Mensaje();

            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                //Obtener los datos del asociado para la creación de los documentos
                RequestAsodni reqAsociado = new RequestAsodni();
                reqAsociado.ASODNI = obj.ASODNI;

                HttpClienteCustom httpClientcustom = new HttpClienteCustom();
                string json_apo201 = httpClientcustom.HttpCliente(Constantes.URL_OBTENER_ASOCIADO, obj);  
                List<AsociadoPrevision> apos = JsonConvert.DeserializeObject<List<AsociadoPrevision>>(json_apo201);
                AsociadoPrevision apo201 = null;
                if (apos != null && apos.Count > 0)
                {
                    apo201 = apos[0];
                }   
                               

                if (apo201 != null)
                {     
                    PrevisionEntity entity = new PrevisionEntity();
                    //entity.FOTO = bytes_foto;
                    //entity.TOKEN = fac.TOKEN;
                    //entity.FECREG_FIRMA_BIO = fac.FECREG;
                    entity.ASOAPEPAT = (apo201.asoapepatdni != null ? apo201.asoapepatdni : "");
                    entity.ASOAPEMAT = (apo201.asoapematdni != null ? apo201.asoapematdni : "");
                    entity.ASOAPENOM = (apo201.asonomdni != null ? apo201.asonomdni : "");
                    entity.ASODNI = (apo201.asodni != null ? apo201.asodni : "");
                    entity.UGEL = (apo201.ugel != null ? apo201.ugel : "");
                    entity.DIRREG = (apo201.prov != null ? apo201.prov : "");
                    entity.ASODIR = (apo201.asodir != null ? apo201.asodir : "");
                    entity.DPTO = (apo201.dpto != null ? apo201.dpto : "");
                    entity.PROVINCIA = (apo201.provincia != null ? apo201.provincia : "");
                    entity.DISTRITO = (apo201.distrito != null ? apo201.distrito : "");
                    entity.ASOTELF1 = (apo201.asotelf1 != null ? apo201.asotelf1 : "");
                    entity.ASOTELF2 = (apo201.asotelf2 != null ? apo201.asotelf2 : "");
                    entity.CELULAR = (apo201.telefono_celular != null ? apo201.telefono_celular : "");
                    entity.CORREO = (apo201.correo != null ? apo201.correo : "");
                    entity.NOMCENEDU = (apo201.nomcenedu != null ? apo201.nomcenedu : "");
                    entity.ASOFRESNOM = (apo201.asofresnom != null ? apo201.asofresnom : "");
                    entity.ASORESNOM = (apo201.asoresnom != null ? apo201.asoresnom : "");
                    entity.ASOANIORESNOM = (apo201.ASOANIORESNOM != null ? apo201.ASOANIORESNOM : "");
                    entity.LPDP = obj.LPDP;
                    entity.FECAUTDESAPO = (apo201.FECAUTDESAPO != null ? apo201.FECAUTDESAPO : "");                    
                    //entity.CODPRODUCTO = codproducto;
                    entity.CODAUDIO = obj.CODAUDIO;
                    entity.TOKEN = obj.TOKEN;
                    entity.FECREG_AUDIO = obj.FECREG;
                    entity.TIPOFIRMA = "AUDIO";


                    DocumentoPrevisionAutorizacionDescuento documentoAutorizacionDescuento = new DocumentoPrevisionAutorizacionDescuento();
                    MemoryStream menStreamAutoDesc = documentoAutorizacionDescuento.crearAutorizacionDescuentoPdf(entity, "NO");

                    DocumentoPrevisionDeclaracionAsociadoV3 documentoDeclaracionAsociado = new DocumentoPrevisionDeclaracionAsociadoV3();
                    MemoryStream memStreamDeclaracion = documentoDeclaracionAsociado.crearDeclaracionAsociadoPdf(entity, "NO");

                    string procesofinal = null;
                    if (procesofinal == null)
                    {
                        procesofinal = "AUDIO";
                    }

                    var content = new MultipartFormDataContent();
                    content.Add(new StringContent(obj.ASODNI), "asodni");
                    content.Add(new StringContent(obj.CODLEAD.ToString()), "codlead");
                    content.Add(new StringContent(obj.NROGESCAM.ToString()), "nrogescam");
                    content.Add(new StringContent(obj.CODAUDIO.ToString()), "codaudio");
                    content.Add(new StringContent(apo201.asonomdni), "nombres");
                    content.Add(new StringContent(apo201.asoapepatdni + " " + apo201.asoapematdni), "apellidos");
                    content.Add(new StringContent((apo201.telefono_celular != null ? apo201.telefono_celular : "")), "celular");
                    content.Add(new StringContent((apo201.correo != null ? apo201.correo : "")), "correo");                    
                    content.Add(new StringContent(procesofinal), "procesofinal");
                    content.Add(new StringContent(obj.USER), "usuario");
                    content.Add(new StringContent(procesofinal.Equals("AUDIO") ? "G" : "L"), "origen");
                    content.Add(new StringContent(obj.CANAL), "canal");


                    HttpContent fileContent = new ByteArrayContent(menStreamAutoDesc.ToArray());
                    fileContent.Headers.ContentDisposition = new System.Net.Http.Headers.ContentDispositionHeaderValue("attachment") { Name = "file_autorizacion_descuento", FileName = "autorizacion_descuento_" + obj.ASODNI + ".pdf" };
                    content.Add(fileContent);

                    fileContent = new ByteArrayContent(memStreamDeclaracion.ToArray());
                    fileContent.Headers.ContentDisposition = new System.Net.Http.Headers.ContentDispositionHeaderValue("attachment") { Name = "file_declaracion_asociado", FileName = "declaracion_asociado_" + obj.ASODNI + ".pdf" };
                    content.Add(fileContent);


                    using (HttpClient httpClient = new HttpClient())
                    {
                        string URL_PROCESAR_DIGITAL = URL_SERVER + "/Documentos/procesardocumentodigitalPrevision";
                        HttpResponseMessage responseMessage = httpClient.PostAsync(URL_PROCESAR_DIGITAL, content).Result;
                        responseMessage.EnsureSuccessStatusCode();
                        string responJsonText = responseMessage.Content.ReadAsStringAsync().Result;
                        responseMessage.Dispose();
                        httpClient.Dispose();
                        Mensaje men = JsonConvert.DeserializeObject<Mensaje>(responJsonText);
                        respuesta.ICONO = men.ICONO;
                        respuesta.MENSAJE = men.MENSAJE;                        
                    }
                }
                else
                {    
                    respuesta.MENSAJE = "PROBLEMAS AL OBTENER INFORMACIÓN DEL DOCENTE";
                    respuesta.ICONO = -3;
                }
            }
            catch (Exception ex)
            {
                string error = ex.Message.Replace("'", "").Replace("\n", "").Replace("\t", "").Replace("\r", "");
                respuesta.MENSAJE = error;
            }
            return JsonConvert.SerializeObject(respuesta, Formatting.Indented);
        }

        [HttpPost]
        public FileContentResult obtenerPreviewDocumentacionAfiliacion(RequestDocumentoAfiliacion obj)
        {
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                RequestAsodni reqAsociado = new RequestAsodni();
                reqAsociado.ASODNI = obj.ASODNI;

                HttpClient httpClient = new HttpClient();
                HttpRequestMessage requestMessage = new HttpRequestMessage(HttpMethod.Post, httpClient.BaseAddress);
                requestMessage.Content = new StringContent(JsonConvert.SerializeObject(reqAsociado, Formatting.Indented), System.Text.Encoding.UTF8, "application/json");
                requestMessage.Content.Headers.ContentType = new MediaTypeHeaderValue("application/json");

                HttpResponseMessage responseMessage = httpClient.PostAsync(Constantes.URL_OBTENER_ASOCIADO, requestMessage.Content).Result;
                responseMessage.EnsureSuccessStatusCode();
                string json_apo201 = responseMessage.Content.ReadAsStringAsync().Result;
                responseMessage.Dispose();
                httpClient.Dispose();

                List<AsociadoPrevision> apos = JsonConvert.DeserializeObject<List<AsociadoPrevision>>(json_apo201);
                AsociadoPrevision apo201 = null;
                if (apos != null && apos.Count > 0)
                {
                    apo201 = apos[0];
                }
                if (apo201 == null)
                {
                    throw new Exception("ERROR AL OBTENER INFORMACION DEL DOCENTE");
                }

                PrevisionEntity entity = new PrevisionEntity();
                //entity.FOTO = bytes_foto;
                //entity.TOKEN = fac.TOKEN;
                //entity.FECREG_FIRMA_BIO = fac.FECREG;
                entity.ASOAPEPAT = (apo201.asoapepatdni != null ? apo201.asoapepatdni : "");
                entity.ASOAPEMAT = (apo201.asoapematdni != null ? apo201.asoapematdni : "");
                entity.ASOAPENOM = (apo201.asonomdni != null ? apo201.asonomdni : "");
                entity.ASODNI = (apo201.asodni != null ? apo201.asodni : "");
                entity.UGEL = (apo201.ugel != null ? apo201.ugel : "");
                entity.DIRREG = (apo201.prov != null ? apo201.prov : "");
                entity.ASODIR = (apo201.asodir != null ? apo201.asodir : "");
                entity.DPTO = (apo201.dpto != null ? apo201.dpto : "");
                entity.PROVINCIA = (apo201.provincia != null ? apo201.provincia : "");
                entity.DISTRITO = (apo201.distrito != null ? apo201.distrito : "");
                entity.ASOTELF1 = (apo201.asotelf1 != null ? apo201.asotelf1 : "");
                entity.ASOTELF2 = (apo201.asotelf2 != null ? apo201.asotelf2 : "");
                //entity.CELULAR = (tokenResponse.CELULAR != null ? tokenResponse.CELULAR : "");
                //entity.CORREO = (tokenResponse.CORREO != null ? tokenResponse.CORREO : "");
                entity.NOMCENEDU = (apo201.nomcenedu != null ? apo201.nomcenedu : "");
                entity.ASOFRESNOM = (apo201.asofresnom != null ? apo201.asofresnom : "");
                entity.ASORESNOM = (apo201.asoresnom != null ? apo201.asoresnom : "");
                entity.ASOANIORESNOM = (apo201.ASOANIORESNOM != null ? apo201.ASOANIORESNOM : "");
                //entity.LPDP = tokenResponse.LPDP;
                entity.FECAUTDESAPO = (apo201.FECAUTDESAPO != null ? apo201.FECAUTDESAPO : "");
                //entity.CODPRODUCTO = codproducto;


                DocumentoPrevisionAutorizacionDescuento documentoAutorizacionDescuento = new DocumentoPrevisionAutorizacionDescuento();
                MemoryStream menStreamAutoDesc = documentoAutorizacionDescuento.crearAutorizacionDescuentoPdf(entity, "NO");

                DocumentoPrevisionDeclaracionAsociadoV3 documentoDeclaracionAsociado = new DocumentoPrevisionDeclaracionAsociadoV3();
                MemoryStream memStreamDeclaracion = documentoDeclaracionAsociado.crearDeclaracionAsociadoPdf(entity, "NO");

                List<MemoryStream> streams = new List<MemoryStream>();
                streams.Add(menStreamAutoDesc);
                streams.Add(memStreamDeclaracion);

                MemoryStream memory_total = new MemoryStream();

                Document document = new Document();
                PdfCopy writer = new PdfCopy(document, memory_total);
                document.Open();

                foreach (MemoryStream stream in streams)
                {
                    PdfReader reader = new PdfReader(stream.ToArray());
                    int numberOfPages = reader.NumberOfPages;
                    PdfImportedPage page;
                    for (int i = 0; i < numberOfPages;)
                    {
                        ++i;
                        page = writer.GetImportedPage(reader, i);
                        writer.AddPage(page);
                    }
                }
                document.Close();

                return File(memory_total.ToArray(), "application/pdf", "HojaResumen.pdf");
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                throw ex;
            }
        }
    }
}