using DocumentosDigitales.Filter;
using DocumentosDigitales.Models;
using iTextSharp.text;
using iTextSharp.text.pdf;
using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.Configuration;
using System.Data;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Threading.Tasks;
using System.Web;
using System.Web.Mvc;

namespace DocumentosDigitales.Controllers
{
    [Authorization]
    public class DocumentosController : Controller
    {
        readonly log4net.ILog log = log4net.LogManager.GetLogger(
            System.Reflection.MethodBase.GetCurrentMethod().DeclaringType
        );
        // GET: /Documentos/
        [HttpGet]
        public void VerSolicitudDocPdf(string asoid, string ideval, string codtipdoc)
        {
            try
            {
                RequestSolicitudDoc doc = new RequestSolicitudDoc();
                doc.ASOID = asoid;
                doc.IDEVAL = ideval;
                doc.CODTIPDOC = codtipdoc;
                HttpClienteCustom httpCliente = new HttpClienteCustom();

                MemoryStream memoryStream = httpCliente.HttpClienteMemoryStream(Constantes.URL_OBTENER_SOLICITUD_DOC_PDF, doc);
                Response.Clear();
                Response.ContentType = "application/pdf";
                Response.AddHeader("Content-Disposition", string.Format("inline;filename={0}", "archivo.pdf"));
                Response.BinaryWrite(memoryStream.ToArray());
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                Response.Clear();
                Response.Write(ExceptionUtil.ExceptionJson(ex));
            }
        }

        [HttpPost]
        public async Task<string> actualizaDocumentosRequisitos()
        {
            try
            {
                string asoid = "";
                if (Request.Params["asoid"] != null)
                    asoid = Request.Params["asoid"];

                string ideval = "";
                if (Request.Params["ideval"] != null)
                    ideval = Request.Params["ideval"];

                string usuario = "";
                if (Request.Params["usuario"] != null)
                    usuario = Request.Params["usuario"];

                string coddoc01 = "";
                if (Request.Params["coddoc01"] != null)
                    coddoc01 = Request.Params["coddoc01"];

                string coddoc02 = "";
                if (Request.Params["coddoc02"] != null)
                    coddoc02 = Request.Params["coddoc02"];

                string coddoc03 = "";
                if (Request.Params["coddoc03"] != null)
                    coddoc03 = Request.Params["coddoc03"];

                string coddoc04 = "";
                if (Request.Params["coddoc04"] != null)
                    coddoc04 = Request.Params["coddoc04"];

                string coddoc05 = "";
                if (Request.Params["coddoc05"] != null)
                    coddoc05 = Request.Params["coddoc05"];

                string coddoc06 = "";
                if (Request.Params["coddoc06"] != null)
                    coddoc06 = Request.Params["coddoc06"];

                string coddoc07 = "";
                if (Request.Params["coddoc07"] != null)
                    coddoc07 = Request.Params["coddoc07"];

                string coddoc08 = "";
                if (Request.Params["coddoc08"] != null)
                    coddoc08 = Request.Params["coddoc08"];

                string coddoc09 = "";
                if (Request.Params["coddoc09"] != null)
                    coddoc09 = Request.Params["coddoc09"];

                string coddoc10 = "";
                if (Request.Params["coddoc10"] != null)
                    coddoc10 = Request.Params["coddoc10"];

                string coddoc11 = "";
                if (Request.Params["coddoc11"] != null)
                    coddoc11 = Request.Params["coddoc11"];

                string coddoc12 = "";
                if (Request.Params["coddoc12"] != null)
                    coddoc12 = Request.Params["coddoc12"];

                //Obtiene la imagen convertida en pdf del cliente delphi
                var request = System.Web.HttpContext.Current.Request;
                MemoryStream ms1 = new MemoryStream();
                MemoryStream ms2 = new MemoryStream();
                MemoryStream ms3 = new MemoryStream();

                var content = new MultipartFormDataContent();
                        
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
                            HttpContent fileContent = new ByteArrayContent(byteArray);
                            fileContent.Headers.ContentDisposition = new System.Net.Http.Headers.ContentDispositionHeaderValue("attachment") { Name = file, FileName = new string(Encoding.UTF8.GetBytes(postedFile.FileName).Select(y => (char)y).ToArray()) };
                            content.Add(fileContent);
                        }
                        i = i + 1;

                    }
                }

                //Actualizar imagenes
                MensajeDeprecate mensaje = null;
                string respuesta = null;
                try
                {
                    //Actualizar imagenes
                    using (HttpClient httpClient = new HttpClient())
                    {
                        content.Add(new StringContent(asoid), "asoid");
                        content.Add(new StringContent(ideval), "ideval");
                        content.Add(new StringContent(usuario), "usuario");
                        content.Add(new StringContent(coddoc01), "coddoc01");
                        content.Add(new StringContent(coddoc02), "coddoc02");
                        content.Add(new StringContent(coddoc03), "coddoc03");
                        content.Add(new StringContent(coddoc04), "coddoc04");
                        content.Add(new StringContent(coddoc05), "coddoc05");
                        content.Add(new StringContent(coddoc06), "coddoc06");
                        content.Add(new StringContent(coddoc07), "coddoc07");
                        content.Add(new StringContent(coddoc08), "coddoc08");
                        content.Add(new StringContent(coddoc09), "coddoc09");
                        content.Add(new StringContent(coddoc10), "coddoc10");
                        content.Add(new StringContent(coddoc11), "coddoc11");
                        content.Add(new StringContent(coddoc12), "coddoc12");

                        HttpResponseMessage responseMessage = httpClient.PostAsync(Constantes.URL_ACTUALIZAR_DOCUMENTOS_REQUISITOS, content).Result;
                        responseMessage.EnsureSuccessStatusCode();
                        string responJsonText = responseMessage.Content.ReadAsStringAsync().Result;
                        responseMessage.Dispose();
                        httpClient.Dispose();
                        MensajeDeprecate mensaje_obj = JsonConvert.DeserializeObject<MensajeDeprecate>(responJsonText);

                        mensaje = new MensajeDeprecate();
                        if (mensaje_obj.icono > 0)
                        {
                            mensaje.icono = 1;
                            mensaje.mensaje = "IMAGEN GRABADA CORRECTAMENTE";
                            mensaje.success = false;
                            respuesta = "S";
                        }

                        else
                        {
                            mensaje.icono = -1;
                            mensaje.mensaje = "NO SE HA GRABADO LA IMAGEN";
                            mensaje.success = false;
                            respuesta = null;
                        }
                        return respuesta;
                    }
                }
                catch (Exception ex)
                {
                    ExceptionUtil.GrabarError(ex);
                }

                return respuesta;
            }
            catch (Exception ex)
            {
                string error = ex.Message.Replace("'", "").Replace("\n", "").Replace("\t", "").Replace("\r", "").Replace("\"", "");
                MensajeDeprecate mensaje = new MensajeDeprecate();
                mensaje.icono = 0;
                mensaje.mensaje = error;
                mensaje.success = false;
                ExceptionUtil.GrabarError(ex);
                return JsonConvert.SerializeObject(mensaje, Formatting.Indented);
            }
        }

        // POST: /Documentos/actualizaDocumentos
        [HttpPost]
        public string actualizaDocumentos()
        {
            HttpClienteCustom httpCliente = new HttpClienteCustom();

            try
            {
                string asoid = ObjectUtil.GetStringOrEmpty(Request.Params["asoid"]);
                string credid = ObjectUtil.GetStringOrEmpty(Request.Params["credid"]);
                string codtipdoc = ObjectUtil.GetStringOrEmpty(Request.Params["codtipdoc"]);
                string asodni = ObjectUtil.GetStringOrEmpty(Request.Params["asodni"]);
                string usuario = ObjectUtil.GetStringOrEmpty(Request.Params["usuario"]);

                RequestAsoid apo = new RequestAsoid();
                apo.ASOID = asoid;
                string json_apo201 = httpCliente.HttpCliente(Constantes.URL_OBTENER_ASOCIADO, apo);
                List<APO201> apos = JsonConvert.DeserializeObject<List<APO201>>(json_apo201);
                APO201 apo201 = null;
                if (apos != null && apos.Count > 0)
                {
                    apo201 = apos[0];
                    asodni = apo201.ASODNI;
                }

                //Obtiene la imagen convertida en pdf del cliente delphi
                var request = System.Web.HttpContext.Current.Request;
                List<ArchivoByte> archivos = new List<ArchivoByte>();
                if (request.Files.Count > 0)
                {
                    int i = 0;
                    foreach (string file in request.Files)
                    {
                        HttpPostedFile postedFile = request.Files[i];
                        if (!postedFile.FileName.Trim().Equals(""))
                        {
                            MemoryStream memoryStream = new MemoryStream();
                            ArchivoByte archivo = new ArchivoByte();
                            BinaryReader b = new BinaryReader(postedFile.InputStream);
                            byte[] byteArray = b.ReadBytes(postedFile.ContentLength);

                            Bitmap srcImage = new Bitmap(postedFile.InputStream);
                            iTextSharp.text.Rectangle pageSize = new iTextSharp.text.Rectangle(0, 0, srcImage.Width, srcImage.Height);
                            var document = new iTextSharp.text.Document(pageSize, 0, 0, 0, 0);
                            iTextSharp.text.pdf.PdfWriter.GetInstance(document, memoryStream).SetFullCompression();
                            if (file.Equals("imagen1"))
                            {
                                archivo.orden = 1;
                            }
                            if (file.Equals("imagen2"))
                            {
                                archivo.orden = 2;
                            }
                            if (file.Equals("imagen3"))
                            {
                                archivo.orden = 3;
                            }
                            if (file.Equals("imagen4"))
                            {
                                archivo.orden = 4;
                            }

                            document.Open();
                            var image = iTextSharp.text.Image.GetInstance(byteArray);
                            document.Add(image);
                            document.Close();
                            archivo.bytes = memoryStream.ToArray();
                            archivos.Add(archivo);
                        }
                        i = i + 1;
                    }
                }
                List<ArchivoByte> SortedList = archivos.OrderBy(o => o.orden).ToList();
                PdfReader pdfReader;
                Document documento=null;
                PdfCopy pdfCopy=null;
                MemoryStream memory = new MemoryStream();
                foreach (ArchivoByte archivoByte in SortedList)
                {
                    if (archivoByte.bytes != null)
                    {
                        pdfReader = new PdfReader(archivoByte.bytes);
                        int numberOfPages = pdfReader.NumberOfPages;
                        if (documento == null)
                        {
                            documento = new Document(pdfReader.GetPageSizeWithRotation(1));
                            pdfCopy = new PdfCopy(documento, memory);
                            documento.Open();
                        }

                        PdfImportedPage pdfImportedPage;
                        for (int i = 0; i < numberOfPages;)
                        {
                            ++i;
                            pdfImportedPage = pdfCopy.GetImportedPage(pdfReader, i);
                            pdfCopy.AddPage(pdfImportedPage);
                        }
                    }
                }
                if (documento != null)
                    documento.Close();

                //Obtiene lista 
                RequestAsoidCredid obj = new RequestAsoidCredid();
                obj.ASOID = asoid;
                obj.CREDID = credid;
                string json_lista_archivos_adjuntos = httpCliente.HttpCliente(Constantes.URL_OBTENER_ARCHIVOS_ADJUNTOS, obj);
                DataTable dt = JsonConvert.DeserializeObject<DataTable>(json_lista_archivos_adjuntos);

                //Unir paginas totales
                Document documentTotal = null;
                PdfImportedPage page = null;
                PdfCopy writer = null;
                MemoryStream ms = new MemoryStream();
                MemoryStream memStream = new MemoryStream();

                if (dt != null && dt.Rows.Count > 0)
                {
                    bool existe = false;
                    //Unir imagenes
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        RequestTipoDocCredito ent = new RequestTipoDocCredito();
                        ent.ASOID = dt.Rows[i]["ASOID"].ToString();
                        ent.CREDID = dt.Rows[i]["CREDID"].ToString();
                        ent.CODTIPDOC = dt.Rows[i]["CODTIPDOC"].ToString();

                        byte[] barray = null;
                        if (dt.Rows[i]["CODTIPDOC"].ToString().Equals(codtipdoc))
                        {
                            barray = memory.ToArray();
                            existe = true;
                        }
                        else
                        {
                            MemoryStream mem = httpCliente.HttpClienteMemoryStream(Constantes.URL_OBTENER_DOCUMENTOS_CREDITO_TIPO, ent);
                            barray = mem.ToArray();
                        }
                        PdfReader reader = new PdfReader(barray);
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

                    //añade a a lista el documento q no existe
                    if (!existe)
                    {
                        PdfReader reader = new PdfReader(memory.ToArray());
                        int numberOfPages = reader.NumberOfPages;

                        for (int j = 0; j < numberOfPages;)

                        {
                            ++j;
                            page = writer.GetImportedPage(reader, j);
                            writer.AddPage(page);
                        }
                    }

                    if (documentTotal!=null)
                        documentTotal.Close();
                }

                //Actualizar imagenes
                string responJsonText = null;
                using (HttpClient httpClient = new HttpClient())
                {
                    string filename = null;
                    if (codtipdoc.Equals("00"))
                    {
                        filename = "file_contrato_credito";
                    }
                    if (codtipdoc.Equals("01"))
                    {
                        filename = "file_contrato_credito";
                    }
                    if (codtipdoc.Equals("02"))
                    {
                        filename = "file_hoja_resumen";
                    }
                    if (codtipdoc.Equals("03"))
                    {
                        filename = "file_carta_autorizacion";
                    }
                    if (codtipdoc.Equals("04"))
                    {
                        filename = "file_carta_autorizacion_onp";
                    }
                    if (codtipdoc.Equals("05"))
                    {
                        filename = "file_pagare";
                    }
                    if (codtipdoc.Equals("06")) 
                    {
                        filename = "file_dni";
                    }
                    if (codtipdoc.Equals("08"))
                    {
                        filename = "file_notaabono";
                    }
                    if (codtipdoc.Equals("12"))
                    {
                        filename = "file_pagodeuda";
                    }
                    if (codtipdoc.Equals("11"))
                    {
                        filename = "file_compradeuda";
                    }
                    if (codtipdoc.Equals("10"))
                    {
                        filename = "file_autorizacion_firma_bio";
                    }
                    if (codtipdoc.Equals("13"))
                    {
                        filename = "file_lpdp";
                    }
                    if (codtipdoc.Equals("14"))
                    {
                        filename = "file_formacion_termino_condiciones";
                    }
                    if (codtipdoc.Equals("15"))
                    {
                        filename = "file_formacion_auto_desembolso";
                    }
                    if (codtipdoc.Equals("16"))
                    {
                        filename = "file_formacion_adenda_convenio";
                    }

                    var content = new MultipartFormDataContent();
                    HttpContent fileContent = new ByteArrayContent(memory.ToArray());
                    fileContent.Headers.ContentDisposition = new System.Net.Http.Headers.ContentDispositionHeaderValue("attachment") { Name = filename, FileName = "archivopdf.pdf" };
                    content.Add(fileContent);

                    fileContent = new ByteArrayContent(memStream.ToArray());
                    fileContent.Headers.ContentDisposition = new System.Net.Http.Headers.ContentDispositionHeaderValue("attachment") { Name = "documentos", FileName ="archivopdf.pdf" };
                    content.Add(fileContent);

                    if (asoid != null)
                    {
                        content.Add(new StringContent(asoid), "asoid");
                    }
                    if (credid != null)
                    {
                        content.Add(new StringContent(credid), "credid");
                    }
                    if (asodni != null)
                    {
                        content.Add(new StringContent(asodni+".pdf"), "documentos");
                    }
                    if (usuario != null)
                    {
                        content.Add(new StringContent(usuario), "usuario");
                    }

                    HttpResponseMessage responseMessage = httpClient.PostAsync(Constantes.URL_ACTUALIZAR_DOCUMENTOS_DIGITALES, content).Result;
                    responseMessage.EnsureSuccessStatusCode();
                    responJsonText = responseMessage.Content.ReadAsStringAsync().Result;
                    responseMessage.Dispose();
                    httpClient.Dispose();
                }
                return responJsonText;
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                return ExceptionUtil.ExceptionJson(ex);
            }
        }

        [HttpGet]
        public void VerCreditosPdf(string asoid, string credid)
        {
            try
            {
                Entidad credito = new Entidad();
                credito.asoid = asoid;
                credito.credid = credid;
                credito.codtipdoc = "07";

                HttpClienteCustom httpCliente = new HttpClienteCustom();

                MemoryStream memoryStream = httpCliente.HttpClienteMemoryStream(Constantes.URL_OBTENER_DOCUMENTOS_CREDITO_TIPO, credito);
                Response.Clear();
                Response.ContentType = "application/pdf";
                Response.AddHeader("Content-Disposition", string.Format("inline;filename={0}", "archivo.pdf"));
                Response.BinaryWrite(memoryStream.ToArray());
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                Response.Clear();
                Response.Write(ExceptionUtil.ExceptionJson(ex));
            }
        }
        /// <summary>
        /// Enviar por correo la documentación del crédito
        /// {
        ///   "ASOID":"0000001415",
        ///   "CREDID":"012002240002446",
        ///   "EMAIL":"juan@gmail.com",
        ///   "CODAPLI":"0001",
        ///   "USUREG":"JCONTRERAS"
        /// }
        /// </summary>
        /// <param name="obj">RequestSendDocCredito</param>
        /// <returns>Cadena de texto en formato application/json</returns>
        [HttpPost]
        public void enviarmensajefacial(RequestSendDocCredito obj)
        {
            string Authorization = Request.Headers["Authorization"];
            string Origin = Request.Headers["Origin"];
            Task.Run(() =>
            {
                log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
            });
            Task.Run(() =>
            {
                try
                {
                    HttpClienteCustom httpcliente = new HttpClienteCustom();
                    List<APO201> apos = httpcliente.HttpCliente<List<APO201>>(Constantes.URL_OBTENER_ASOCIADO, obj, Authorization, Origin);
                    APO201 apo201 = null;
                    if (apos != null && apos.Count > 0)
                    {
                        apo201 = apos[0];
                    }

                    HttpClienteCustom httpCliente = new HttpClienteCustom();
                    List<ResponseTasa> respuestas = httpCliente.HttpCliente<List<ResponseTasa>>(Constantes.URL_ENVIAR_MENSAJE, obj,Authorization,Origin);
                    if (respuestas != null && respuestas.Count > 0)
                    {
                        ResponseTasa res = respuestas[0];
                        if (res != null && res.mensaje == null)
                        {
                            RequestCorreoMensajeFacial objCorreo = new RequestCorreoMensajeFacial()
                            {
                                ASOAPENOMDNI = apo201.ASOAPENOMDNI,
                                ASOID = obj.ASOID,
                                CREDID = obj.CREDID,
                                EMAIL = obj.EMAIL
                            };
                            HttpClienteCustom httpClient = new HttpClienteCustom();
                            string json = httpClient.HttpCliente(Constantes.URL_ENVIAR_CORREO_MENSAJE_FACIAL, objCorreo, null);
                            Mensaje motivo = JsonConvert.DeserializeObject<Mensaje>(json);

                            RequestProcesoLog objlog = new RequestProcesoLog();
                            if (motivo.ICONO == 1)
                            {
                                objlog.ASOID = obj.ASOID;
                                if (apo201 != null)                                
                                    objlog.ASODNI = apo201.ASODNI;
                                objlog.CODAPLI = obj.CODAPLI;  // "005";
                                objlog.IDACC = "056";
                                objlog.CODTABNOM = "CREDID";
                                objlog.CODTABVAL = obj.CREDID;
                                objlog.DESLOG = "Envío de documentos del crédito al correo: " + obj.EMAIL;
                                objlog.USUREG = obj.USUREG;

                                string json_mensae = httpCliente.HttpCliente(Constantes.URL_ENVIO_CORREO_CRE_LOG, objlog);
                            }

                        }
                    }
                }
                catch (Exception ex)
                {
                    ExceptionUtil.GrabarError(ex);
                }
            });
        }

        /// <summary>
        /// Reconocimiento facial afiliación - Firma eletrónica
        /// Firma electrónica
        /// </summary>
        /// <returns></returns>

        [HttpPost]
        public string reconocimientofacialPrevision()
        {
            ResponseReconocimiento respuesta = new ResponseReconocimiento();
            try
            {
                string Authorization = Request.Headers["Authorization"];
                string Origin = Request.Headers["Origin"];
                string capturaFacial = "";
                string codproducto = ObjectUtil.GetStringOrEmpty(Request.Params["codproducto"]);
                string asoid = ObjectUtil.GetStringOrEmpty(Request.Params["asoid"]);
                string asodni = ObjectUtil.GetStringOrEmpty(Request.Params["asodni"]);
                string usureg = ObjectUtil.GetStringOrEmpty(Request.Params["usureg"]);
                string token = ObjectUtil.GetStringOrEmpty(Request.Params["token"]);
                string fecemidoc = ObjectUtil.GetStringOrEmpty(Request.Params["fecemidoc"]);
                string fecexpdoc = ObjectUtil.GetStringOrEmpty(Request.Params["fecexpdoc"]);
                string flgnocaduca = ObjectUtil.GetStringOrEmpty(Request.Params["flgnocaduca"]);
                string flgvalidoreniec = ObjectUtil.GetStringOrEmpty(Request.Params["flgvalidoreniec"]);
                string codapli = ObjectUtil.GetStringOrEmpty(Request.Params["codapli"]);
                string mobile = ObjectUtil.GetStringOrEmpty(Request.Params["mobile"]);
                string phone = ObjectUtil.GetStringOrEmpty(Request.Params["phone"]);
                decimal? codarecarcons = ObjectUtil.GetDecimalOrNull(Request.Params["codarecarcons"]);
                string dispositivo = ObjectUtil.GetStringOrEmpty(Request.Params["dispositivo"]);
                string latitude = ObjectUtil.GetStringOrEmpty(Request.Params["latitude"]);
                string longitude = ObjectUtil.GetStringOrEmpty(Request.Params["longitude"]);
                string os = ObjectUtil.GetStringOrEmpty(Request.Params["os"]);
                string table = ObjectUtil.GetStringOrEmpty(Request.Params["table"]);
                string ua = ObjectUtil.GetStringOrEmpty(Request.Params["ua"]);
                string useragent = ObjectUtil.GetStringOrEmpty(Request.Params["useragent"]);
                string codopcion = ObjectUtil.GetStringOrEmpty(Request.Params["codopcion"]);

                string procesofinal = null;
                HttpClienteCustom httpcliente = new HttpClienteCustom();
                //Obtener la captura facial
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
                            capturaFacial = Convert.ToBase64String(byteArray, 0, byteArray.Length);
                        }
                        i = i + 1;
                    }
                }

                string URL_SERVER = ConfigurationManager.AppSettings.Get("URL_SERVER");

                //Obtener la información del token
                string URL_OBTENER_TOKEN = URL_SERVER + "/Token/ObtenerDatosToken";

                Token tokenObj = new Token();
                tokenObj.TOKEN = Convert.ToInt32(token);

                HttpClient httpClient = new HttpClient();
                HttpRequestMessage requestMessage = new HttpRequestMessage(HttpMethod.Post, httpClient.BaseAddress);
                requestMessage.Content = new StringContent(JsonConvert.SerializeObject(tokenObj, Formatting.Indented), System.Text.Encoding.UTF8, "application/json");
                requestMessage.Content.Headers.ContentType = new MediaTypeHeaderValue("application/json");

                HttpResponseMessage responseMessage = httpClient.PostAsync(URL_OBTENER_TOKEN, requestMessage.Content).Result;
                responseMessage.EnsureSuccessStatusCode();
                string json_token = responseMessage.Content.ReadAsStringAsync().Result;
                responseMessage.Dispose();
                httpClient.Dispose();

                List<Token> tokens = JsonConvert.DeserializeObject<List<Token>>(json_token);
                Token tokenResponse = tokens[0];

                if (tokenResponse == null)
                {
                    respuesta.MENSAJE = "PROBLEMAS AL OBTENER EL TOKEN";
                    return JsonConvert.SerializeObject(respuesta, Formatting.Indented);
                }

                // Validar que no exista solicitud de afiliacion biofacial creada.               
                if (tokenResponse.TOKENBIOFACIAL != null)
                {
                    MensajeVal msj = new MensajeVal();
                    msj.ICONO = 1;
                    msj.MENSAJE = "Ya generó los documentos de afiliación";
                    return JsonConvert.SerializeObject(msj, Formatting.Indented);
                }


                //Obtener los datos del asociado para la creación de los documentos
                RequestAsodni reqAsociado = new RequestAsodni();
                reqAsociado.ASODNI = asodni;

                httpClient = new HttpClient();
                requestMessage = new HttpRequestMessage(HttpMethod.Post, httpClient.BaseAddress);
                requestMessage.Content = new StringContent(JsonConvert.SerializeObject(reqAsociado, Formatting.Indented), System.Text.Encoding.UTF8, "application/json");
                requestMessage.Content.Headers.ContentType = new MediaTypeHeaderValue("application/json");

                responseMessage = httpClient.PostAsync(Constantes.URL_OBTENER_ASOCIADO, requestMessage.Content).Result;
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
                    respuesta.MENSAJE = "PROBLEMAS AL OBTENER LA FOTO";
                    return JsonConvert.SerializeObject(respuesta, Formatting.Indented);
                }

                httpClient = new HttpClient();
                requestMessage = new HttpRequestMessage(HttpMethod.Post, httpClient.BaseAddress);
                responseMessage = httpClient.PostAsync(Constantes.URL_OBTENER_PARAMETRO, requestMessage.Content).Result;
                responseMessage.EnsureSuccessStatusCode();
                string json_param = responseMessage.Content.ReadAsStringAsync().Result;
                responseMessage.Dispose();
                httpClient.Dispose();
                List<CRE_PAR_GEN_SIS> lista_parametros = JsonConvert.DeserializeObject<List<CRE_PAR_GEN_SIS>>(json_param);
                decimal total_intento = 0;
                if (lista_parametros != null && lista_parametros.Count > 0)
                {
                    CRE_PAR_GEN_SIS cre = lista_parametros[0];
                    if (cre.mensaje != null)
                    {
                        respuesta.MENSAJE = cre.mensaje;
                        return JsonConvert.SerializeObject(respuesta, Formatting.Indented);
                    }
                    total_intento = cre.CANINTFAC;
                }

                string URL_SERVICE_BIO = ConfigurationManager.AppSettings.Get("SERVICE_BIO");

                FacialRequest obj = new FacialRequest();
                obj.nuDni = asodni;
                obj.CORTAR = false;
                obj.USUREG = usureg;
                obj.CODAPLI = codapli;
                obj.capturaFacial = capturaFacial;
                obj.PROCESO = 1;
                obj.MOBILE = mobile;
                obj.PHONE = phone;
                obj.CODARECARCONS = codarecarcons;
                obj.DISPOSITIVO = dispositivo;
                obj.LATITUDE = latitude;
                obj.LONGITUDE = longitude;
                obj.OS = os;
                obj.TABLET = table;
                obj.UA = ua;
                obj.USERAGENT = useragent;
                obj.CODOPCION = codopcion;


                FacialResponse fac = null;

                if (ConfigurationManager.AppSettings.Get("PRODUCCION_BIO_FACIAL").Equals("S"))
                {
                    fac = httpcliente.HttpCliente<FacialResponse>(Constantes.URL_VERIFICAR_FACIAL, obj, Authorization, Origin);
                    if (fac.MENSAJE != null)
                    {
                        respuesta.INTENTOFALTANTE = Convert.ToInt32(total_intento);
                        respuesta.MENSAJE = fac.MENSAJE;
                        return JsonConvert.SerializeObject(respuesta, Formatting.Indented);
                    }
                }
                else
                {
                    fac = new FacialResponse();
                    fac.IDENTIFICACION = true;
                    fac.CODBIOFACIAL = 810.0M;
                    fac.FECREG = "23/10/2020 11:00:11";
                    fac.TOKEN = "Y7YI1XPK04P4I$P$PXPP7";
                }

                if (fac != null && fac.IDENTIFICACION)
                {
                    string json_guardar = grabarTokenIntentoBio(tokenResponse);
                    ResponseIntento obj_intento = JsonConvert.DeserializeObject<ResponseIntento>(json_guardar);
                    if (obj_intento != null && obj_intento.MENSAJE != null)
                    {
                        return JsonConvert.SerializeObject(respuesta, Formatting.Indented);
                    }
                    byte[] bytes_foto = null;
                    try
                    {
                        string URL_OBTENER_FOTO = URL_SERVICE_BIO + "/Reniec/ObtenerFotoReniec";
                        HttpClient httpClientx = new HttpClient();
                        HttpRequestMessage requestMessagex = new HttpRequestMessage(HttpMethod.Post, httpClientx.BaseAddress);
                        requestMessagex.Content = new StringContent(JsonConvert.SerializeObject(fac, Formatting.Indented), System.Text.Encoding.UTF8, "application/json");
                        requestMessagex.Content.Headers.ContentType = new MediaTypeHeaderValue("application/json");

                        HttpResponseMessage responseMessagex = httpClientx.PostAsync(URL_OBTENER_FOTO, requestMessagex.Content).Result;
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
                        respuesta.MENSAJE = "PROBLEMAS AL OBTENER LA FOTO";
                        return JsonConvert.SerializeObject(respuesta, Formatting.Indented); ;
                    }

                    PrevisionEntity entity = new PrevisionEntity();
                    entity.FOTO = bytes_foto;
                    entity.TOKEN = fac.TOKEN;
                    entity.FECREG_FIRMA_BIO = fac.FECREG;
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
                    entity.CELULAR = (tokenResponse.CELULAR != null ? tokenResponse.CELULAR : "");
                    entity.CORREO = (tokenResponse.CORREO != null ? tokenResponse.CORREO : "");
                    entity.NOMCENEDU = (apo201.nomcenedu != null ? apo201.nomcenedu : "");
                    entity.ASOFRESNOM = (apo201.asofresnom != null ? apo201.asofresnom : "");
                    entity.ASORESNOM = (apo201.asoresnom != null ? apo201.asoresnom : "");
                    entity.ASOANIORESNOM = (apo201.ASOANIORESNOM != null ? apo201.ASOANIORESNOM : "");
                    entity.LPDP = tokenResponse.LPDP;
                    entity.FECAUTDESAPO = (apo201.FECAUTDESAPO != null ? apo201.FECAUTDESAPO : "");
                    entity.CODPRODUCTO = codproducto;
                    entity.DESREFVIV = apo201.ASODIR_REFERENCIA;


                    DocumentoPrevisionAutorizacionDescuento documentoAutorizacionDescuento = new DocumentoPrevisionAutorizacionDescuento();
                    MemoryStream menStreamAutoDesc = documentoAutorizacionDescuento.crearAutorizacionDescuentoPdf(entity, "SI");

                    DocumentoPrevisionDeclaracionAsociadoV3 documentoDeclaracionAsociado = new DocumentoPrevisionDeclaracionAsociadoV3();
                    MemoryStream memStreamDeclaracion = documentoDeclaracionAsociado.crearDeclaracionAsociadoPdf(entity, "SI");

                    if (procesofinal == null)
                    {
                        procesofinal = "BIOFACIAL";
                    }

                    var content = new MultipartFormDataContent();
                    content.Add(new StringContent(asodni), "asodni");
                    content.Add(new StringContent(fac.TOKEN), "token");
                    content.Add(new StringContent(apo201.asonomdni), "nombres");
                    content.Add(new StringContent(apo201.asoapepatdni + " " + apo201.asoapematdni), "apellidos");
                    content.Add(new StringContent((tokenResponse.CELULAR != null ? tokenResponse.CELULAR : "")), "celular");
                    content.Add(new StringContent((tokenResponse.CORREO != null ? tokenResponse.CORREO : "")), "correo");
                    content.Add(new StringContent((fecemidoc != null ? fecemidoc : "")), "fecemidoc");
                    content.Add(new StringContent(fecexpdoc != null ? fecexpdoc : ""), "fecexpdoc");
                    content.Add(new StringContent(flgnocaduca != null ? flgnocaduca : ""), "flgnocaduca");
                    content.Add(new StringContent(flgvalidoreniec != null ? flgvalidoreniec : ""), "flgvalidoreniec");
                    content.Add(new StringContent(procesofinal), "procesofinal");
                    content.Add(new StringContent(usureg), "usuario");
                    content.Add(new StringContent(fac.CODBIOFACIAL.ToString()), "codbiofacial");
                    content.Add(new StringContent(procesofinal.Equals("BIOFACIAL") ? "G" : "L"), "origen");
                    content.Add(new StringContent(token), "sfe_token");

                    HttpContent fileContent = new ByteArrayContent(menStreamAutoDesc.ToArray());
                    fileContent.Headers.ContentDisposition = new System.Net.Http.Headers.ContentDispositionHeaderValue("attachment") { Name = "file_autorizacion_descuento", FileName = "autorizacion_descuento_" + asodni + ".pdf" };
                    content.Add(fileContent);

                    fileContent = new ByteArrayContent(memStreamDeclaracion.ToArray());
                    fileContent.Headers.ContentDisposition = new System.Net.Http.Headers.ContentDispositionHeaderValue("attachment") { Name = "file_declaracion_asociado", FileName = "declaracion_asociado_" + asodni + ".pdf" };
                    content.Add(fileContent);


                    using (httpClient = new HttpClient())
                    {
                        string URL_PROCESAR_DIGITAL = URL_SERVER + "/Documentos/procesardocumentodigitalPrevision";

                        responseMessage = httpClient.PostAsync(URL_PROCESAR_DIGITAL, content).Result;
                        responseMessage.EnsureSuccessStatusCode();
                        string responJsonText = responseMessage.Content.ReadAsStringAsync().Result;
                        responseMessage.Dispose();
                        httpClient.Dispose();
                        Mensaje men = JsonConvert.DeserializeObject<Mensaje>(responJsonText);
                        respuesta.ICONO = men.ICONO;
                        respuesta.MENSAJE = men.MENSAJE;
                        respuesta.INTENTO = 1;
                        respuesta.INTENTOFALTANTE = Convert.ToInt16(total_intento - obj_intento.NROINTENTO);
                    }
                }
                else
                {
                    //Identificacion es false y reniec no validó la imagen (Contabiliza un intento)
                    string json_guardar = grabarTokenIntentoBio(tokenResponse);
                    ResponseIntento obj_intento = JsonConvert.DeserializeObject<ResponseIntento>(json_guardar);
                    if (obj_intento != null && obj_intento.MENSAJE != null)
                    {
                        return JsonConvert.SerializeObject(respuesta, Formatting.Indented);
                    }

                    int intentos = Convert.ToInt16(total_intento - obj_intento.NROINTENTO);

                    string strin_intento = "";
                    if (intentos == 1)
                        strin_intento = intentos + " INTENTO";
                    else
                        strin_intento = intentos + " INTENTOS";

                    respuesta.MENSAJE = "IDENTIFICACIÓN INCORRECTA, TE QUEDA " + strin_intento;
                    respuesta.INTENTO = intentos;
                    respuesta.INTENTOFALTANTE = intentos;
                }
            }
            catch (Exception ex)
            {
                string error = ex.Message.Replace("'", "").Replace("\n", "").Replace("\t", "").Replace("\r", "");
                respuesta.MENSAJE = error;
            }
            return JsonConvert.SerializeObject(respuesta, Formatting.Indented);
        }

        /// <summary>
        /// Reconocimiento facial créditos - firma electrónica
        /// </summary>
        /// <returns></returns>
        [HttpPost]
        public string reconocimientofacialfirmaelec(RequestReconocimientoFacial request_credito)
        {
            string json = null;
            DocumentacionUtil documentacionUtil = new DocumentacionUtil();
            try
            {
                // Validar que no exista solicitud de credito biofacial creada.
                HttpClienteCustom httpClientcustom = new HttpClienteCustom();
                string jsonVal = httpClientcustom.HttpCliente(Constantes.URL_VALIDADOCU_CRE, request_credito);
                List<ResponseData> list = JsonConvert.DeserializeObject<List<ResponseData>>(jsonVal);
                if (list.Count > 0 && list[0].ICONO == -1)
                {
                    MensajeVal msj = new MensajeVal();
                    msj.ICONO = 0;
                    msj.MENSAJE = "Error al obtener los datos del docente";
                    return JsonConvert.SerializeObject(msj, Formatting.Indented);
                }
                if (list.Count > 0 && list[0].NROREG > 0)
                {
                    MensajeVal msj = new MensajeVal();
                    msj.ICONO = 1;
                    msj.MENSAJE = "Ya generó los documentos del crédito";
                    return JsonConvert.SerializeObject(msj, Formatting.Indented);
                }

                MemoryStream memory;
                ResponseReconocimiento respuesta = documentacionUtil.GenerarDocumentosCreditoFileDigital(request_credito, true, out memory, false);
                json = JsonConvert.SerializeObject(respuesta, Formatting.Indented);
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                json = ExceptionUtil.ExceptionJson(ex);
            }
            return json;
        }
        /// <summary>
        /// Reconocimiento facial - sistema de créditos
        /// </summary>
        /// <returns></returns>
        [HttpPost]
        public string reconocimientofacial()
        {
            string json = null;
            DocumentacionUtil documentacionUtil = new DocumentacionUtil();
            try
            {
                string capturaFacial = "";
                RequestReconocimientoFacial request_credito = new RequestReconocimientoFacial();
                request_credito.ASOID = ObjectUtil.GetStringOrNull(Request.Params["asoid"]);
                request_credito.CREDID = ObjectUtil.GetStringOrNull(Request.Params["credid"]);
                request_credito.USUREG = ObjectUtil.GetStringOrNull(Request.Params["usureg"]);
                request_credito.OPCION = 1;
                request_credito.CODAPLI = "005";
                request_credito.DISPOSITIVO = "DESKTOP";
                request_credito.CODARECARCONS = 23;
                request_credito.USERAGENT = "Delphi";
                request_credito.OS = "Windows";
                request_credito.CODOPCION = "000367";
                request_credito.PROCESO = 1;


                // Validar que no exista solicitud de credito biofacial creada.
                HttpClienteCustom httpClientcustom = new HttpClienteCustom();
                string jsonVal = httpClientcustom.HttpCliente(Constantes.URL_VALIDADOCU_CRE, request_credito);
                List<ResponseData> list = JsonConvert.DeserializeObject<List<ResponseData>>(jsonVal);
                if (list.Count > 0 && list[0].ICONO == -1)
                {
                    MensajeVal msj = new MensajeVal();
                    msj.ICONO = 0;
                    msj.MENSAJE = "Error al obtener los datos del docente";
                    return JsonConvert.SerializeObject(msj, Formatting.Indented);
                }
                if (list.Count > 0 && list[0].NROREG > 0)
                {
                    MensajeVal msj = new MensajeVal();
                    msj.ICONO = 1;
                    msj.INTENTO = 1;
                    msj.MENSAJE = "Ya generó los documentos del crédito";
                    return JsonConvert.SerializeObject(msj, Formatting.Indented);
                }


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
                            capturaFacial = Convert.ToBase64String(byteArray, 0, byteArray.Length);
                        }
                        i = i + 1;
                    }
                }
                request_credito.CORTAR = true;
                request_credito.capturaFacial = capturaFacial;
                MemoryStream memory;
                ResponseReconocimiento respuesta = documentacionUtil.GenerarDocumentosCreditoFileDigital(request_credito, true, out memory,false);
                json = JsonConvert.SerializeObject(respuesta, Formatting.Indented);
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                json = ExceptionUtil.ExceptionJson(ex);
            }
            return json;
        }
        /// <summary>
        /// Reconocimiento facial - web/app
        /// </summary>
        /// <returns></returns>
        [HttpPost]
        public string reconocimientofacialapp(RequestReconocimientoFacial request_credito)
        {
            string json = null;
            DocumentacionUtil documentacionUtil = new DocumentacionUtil();
            try
            {
                string Authorization = Request.Headers["Authorization"];
                string Origin = Request.Headers["Origin"];
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(request_credito, Formatting.Indented));
                });
                
                // Validar que no exista solicitud de credito biofacial creada.
                HttpClienteCustom httpClientcustom = new HttpClienteCustom();
                string jsonVal = httpClientcustom.HttpCliente(Constantes.URL_VALIDADOCU_CRE, request_credito);
                List<ResponseData> list = JsonConvert.DeserializeObject<List<ResponseData>>(jsonVal);
                if (list.Count > 0 && list[0].ICONO == -1)
                {
                    MensajeValWebApp msj = new MensajeValWebApp();
                    msj.ICONO = 0;
                    msj.MENSAJE = "Error al obtener los datos del docente";
                    return JsonConvert.SerializeObject(msj, Formatting.Indented);
                }
                if (list.Count > 0 && list[0].NROREG > 0)
                {
                    MensajeValWebApp msj = new MensajeValWebApp();
                    msj.ICONO = 1;
                    msj.MENSAJE = "Ya generó los documentos del crédito";
                    return JsonConvert.SerializeObject(msj, Formatting.Indented);
                }

                MemoryStream memory;
                ResponseReconocimiento respuesta = documentacionUtil.GenerarDocumentosCreditoFileDigital(request_credito, true, out memory,false);
                json=JsonConvert.SerializeObject(respuesta, Formatting.Indented);
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                json = ExceptionUtil.ExceptionJson(ex);
            }
            return json;
        }
        /// <summary>
        ///  Generar Documentos digitales de créditos
        /// </summary>
        /// <returns></returns>
        [HttpPost]
        public string actualizardocumentodigital(RequestReconocimientoFacial request_credito)
        {
            string json = null;
            DocumentacionUtil documentacionUtil = new DocumentacionUtil();
            try
            {
                string Authorization = Request.Headers["Authorization"];
                string Origin = Request.Headers["Origin"];
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(request_credito, Formatting.Indented));
                });
                MemoryStream memory;
                ResponseReconocimiento respuesta = documentacionUtil.GenerarDocumentosCreditoFileDigital(request_credito,true, out memory,true);
                json = JsonConvert.SerializeObject(respuesta, Formatting.Indented);
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                json = ExceptionUtil.ExceptionJson(ex);
            }
            return json;
        }

        /// <summary>
        /// Documentos de créditos vacío
        /// Visualiza en el sistema de créditos
        /// </summary>
        [HttpGet]
        public void imprimirdocumentoscredito()
        {
            try
            {
                RequestAsoidCredid obj = new RequestAsoidCredid();
                obj.ASOID = ObjectUtil.GetStringOrNull(Request.Params["asoid"]);
                obj.CREDID = ObjectUtil.GetStringOrNull(Request.Params["credid"]);

                DocumentacionUtil documentacionUtil = new DocumentacionUtil();
                MemoryStream memoryStream= documentacionUtil.GenerarDocumentosCredito(obj);

                Response.Clear();
                Response.ContentType = "application/pdf";
                Response.AddHeader("Content-Disposition", string.Format("inline;filename={0}", "DocumentacionCredito.pdf"));
                Response.BinaryWrite(memoryStream.ToArray());
            }
            catch(Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                Response.Clear();
                Response.Write(ExceptionUtil.ExceptionJson(ex));
            }
        }
        /// <summary>
        /// Enviar por correo la documentación - vacío
        /// {
        ///   "ASOID":"0000001415",
        ///   "CREDID":"012002240002446",
        ///   "EMAIL":"juan@gmail.com"
        /// }
        /// </summary>
        /// <param name="obj">RequestSendDocCredito</param>
        /// <returns>Cadena de texto en formato application/json</returns>
        [HttpPost]
        public string enviardocumentoscredito(RequestSendDocCredito obj)
        {
            string json = "";
            Mensaje msj = new Mensaje();
            try
            {
                string Authorization = Request.Headers["Authorization"];
                string Origin = Request.Headers["Origin"];
                Task.Run(() => 
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                HttpClienteCustom httpcliente = new HttpClienteCustom();
                List<APO201> apos = httpcliente.HttpCliente<List<APO201>>(Constantes.URL_OBTENER_ASOCIADO, obj,Authorization,Origin);
                APO201 apo201 = null;
                if (apos != null && apos.Count > 0)
                {
                    apo201 = apos[0];
                }

                CRE301_IMPRIME_DOC cre301doc = new CRE301_IMPRIME_DOC();
                if (apo201 != null)
                {
                    cre301doc.ASOTIPID = apo201.ASOTIPID;
                    cre301doc.REGPENID = apo201.REGPENID;
                }
                cre301doc.PRESENCIAL = "N";

                string json_documentos = httpcliente.HttpCliente(Constantes.URL_LISTAR_DOCUMENTOS_CREDITO_IMPRESION, cre301doc);
                List<CRE301_IMPRIME_DOC> documentos = JsonConvert.DeserializeObject<List<CRE301_IMPRIME_DOC>>(json_documentos);
                if (documentos != null && documentos.Count > 0)
                {
                    string documentosKeysString = String.Format("({0})", string.Join(",", documentos.ToDictionary(x => x.CODTIPDOC).Keys));

                    RequestCorreoDocumentosCredito objCorreo = new RequestCorreoDocumentosCredito()
                    {
                        documentosKeysString = documentosKeysString,
                        NombreAnio = DocumentacionUtil.getNombreAnio(),
                        ASOTIPID = apo201.ASOTIPID,
                        REGPENID = apo201.REGPENID,
                        ASOID = obj.ASOID,
                        CREDID = obj.CREDID,
                        EMAIL = obj.EMAIL,
                        REGPENDES = apo201.REGPENDES
                    };

                    HttpClienteCustom httpClient = new HttpClienteCustom();
                    string jsonResult = httpClient.HttpCliente(Constantes.URL_ENVIAR_CORREO_CINCO_INTENTOS_FALLIDOS, objCorreo, null);
                    Mensaje motivo = JsonConvert.DeserializeObject<Mensaje>(jsonResult);

                    msj.ICONO = motivo.ICONO;
                    msj.MENSAJE = motivo.MENSAJE;
                }
                else
                {
                    msj.MENSAJE = "NO HAY DOCUMENTOS CONFIGURADOS";
                }
                json = JsonConvert.SerializeObject(msj, Formatting.Indented);
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                json = ExceptionUtil.ExceptionJson(ex);
            }
            return json;
        }


        /// <summary>
        /// Descargar los documentos de crédito
        /// para ser impresos
        /// </summary>
        /// <param name="obj"></param>
        /// <returns></returns>    
        [HttpPost]
        public FileContentResult descargardocumentocredito(RequestDocumentoCredito obj)
        {
            try
            {
                string Authorization = Request.Headers["Authorization"];
                string Origin = Request.Headers["Origin"];
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                HttpClienteCustom httpcliente = new HttpClienteCustom();
                List<CreditoEntity> list = httpcliente.HttpCliente< List<CreditoEntity>>(Constantes.URL_OBTENER_CREDITO, obj,Authorization,Origin);
                CreditoEntity entity = null;
                if (list != null && list.Count > 0)
                {
                    entity = list[0];
                }

                //Contrato del crédito
                if (obj.CODTIPDOC.Equals("01"))
                {
                    DocumentoContratoCreditoV2 documentoContratoCredito = new DocumentoContratoCreditoV2();
                    MemoryStream menStreamContrato = documentoContratoCredito.crearContratoCreditoPdf(entity, false);
                    return File(menStreamContrato.ToArray(), "application/pdf", "ContratoCredito.pdf");
                }
                //Hoja de resumen
                if (obj.CODTIPDOC.Equals("02"))
                {
                    string json_cronograma = httpcliente.HttpCliente(Constantes.URL_OBTENER_CRONOGRAMA, obj);
                    List<CronogramaEntity> cronograma = JsonConvert.DeserializeObject<List<CronogramaEntity>>(json_cronograma);
                    CronogramaEntity cron = null;
                    if (cronograma != null && cronograma.Count > 0)
                    {
                        cron = cronograma[0];
                    }
                    DocumentoHojaResumenWebV2 documentoHojaResumen = new DocumentoHojaResumenWebV2();
                    MemoryStream memStreamHojaResumen = documentoHojaResumen.crearHojaResumen(entity, cronograma, false);
                    return File(memStreamHojaResumen.ToArray(), "application/pdf", "HojaResumen.pdf");
                }
                //Hoja de resumen
                if (obj.CODTIPDOC.Equals("03") || obj.CODTIPDOC.Equals("04"))
                {
                    string json_apo201 = httpcliente.HttpCliente(Constantes.URL_OBTENER_ASOCIADO, obj);
                    List<APO201> apos = JsonConvert.DeserializeObject<List<APO201>>(json_apo201);
                    APO201 apo201 = null;
                    if (apos != null && apos.Count > 0)
                    {
                        apo201 = apos[0];
                    }
                    string nameFileAutorizacion = "";
                    MemoryStream memStreamAutorizacionDescuento = null;                    
                    if (apo201!= null && apo201.ASOTIPID.Equals("CE") &&
                            (entity != null && entity.NROAUTONP != null && !entity.NROAUTONP.Equals("")) &&
                        (apo201.REGPENID.Equals("02") || apo201.REGPENID.Equals("04")))
                    {
                        entity.REGPENDES = apos[0].REGPENDES;
                        entity.REGPENID = apos[0].REGPENID;
                        DocumentoAutorizacionDescuentoCEyONP x = new DocumentoAutorizacionDescuentoCEyONP();
                        memStreamAutorizacionDescuento = x.crearAutorizacionPdf(entity, apo201.PRESTACION, false);
                        nameFileAutorizacion = "AutorizacionDescuentoONP.pdf";
                    }
                    else
                    {
                        //lista de combincaciones 
                        List<CreditoEntity> ListCombinacionesAutoDscto = httpcliente.HttpCliente<List<CreditoEntity>>(Constantes.URL_LISTAR_COMBINCACIONES_AUTDSCTO, obj, null, null);

                        DocumentoAutorizacionDescuento x = new DocumentoAutorizacionDescuento();
                        memStreamAutorizacionDescuento = x.crearAutorizacionDescuentoPdf(entity, ListCombinacionesAutoDscto, false);
                        nameFileAutorizacion = "AutorizacionDescuentoPanilla.pdf";
                    }
                    
                    return File(memStreamAutorizacionDescuento.ToArray(), "application/pdf", nameFileAutorizacion);
                }
                //Pagare
                if (obj.CODTIPDOC.Equals("05"))
                {
                    DocumentoPagare documentoPagare = new DocumentoPagare();
                    MemoryStream memStreamPagare = documentoPagare.crearPagarePdf(entity, false);
                    return File(memStreamPagare.ToArray(), "application/pdf", "Pagare.pdf");
                }
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                throw ex;
            }
            return null;
        }

        private string grabarTokenIntentoBio(Token obj)
        {
            String stoken = Convert.ToString(obj.TOKEN);
            string URL_SERVER = ConfigurationManager.AppSettings.Get("URL_SERVER");
            string URL_GUARDAR_INTENTO = URL_SERVER + "/Documentos/guardarTokenBioIntento";
            HttpClient httpClient = new HttpClient();
            HttpRequestMessage requestMessage = new HttpRequestMessage(HttpMethod.Post, httpClient.BaseAddress);
            requestMessage.Content = new StringContent(JsonConvert.SerializeObject(obj, Formatting.Indented), System.Text.Encoding.UTF8, "application/json");
            requestMessage.Content.Headers.ContentType = new MediaTypeHeaderValue("application/json");
            HttpResponseMessage responseMessage = httpClient.PostAsync(URL_GUARDAR_INTENTO, requestMessage.Content).Result;
            responseMessage.EnsureSuccessStatusCode();
            string json_param = responseMessage.Content.ReadAsStringAsync().Result;
            responseMessage.Dispose();
            httpClient.Dispose();
            return json_param;
        }
        [HttpPost]
        public FileContentResult descargarestadocuenta(EstadoCuentaRequest obj)
        {
            try
            {
                string Authorization = Request.Headers["Authorization"];
                string Origin = Request.Headers["Origin"];
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                HttpClienteCustom httpcliente = new HttpClienteCustom();
                EstadoCuentaEntity objestado = httpcliente.HttpCliente<EstadoCuentaEntity>(Constantes.URL_DESCARGAR_ESTADO_CUENTA, obj,Authorization,Origin);
                List<EstadoCuentaCabEntity> cabecera = objestado.CABECERA;
                List<EstadoCuentaDetEntity> detalle = objestado.DETALLE;
                EstadoCuentaCabEntity entity = cabecera[0];
                DocumentoEstadoCuenta rep = new DocumentoEstadoCuenta();
                MemoryStream memStream = rep.crearEstadoCuentaPdf(entity, detalle);
                if (obj.ENCRIPTADO)
                {
                    MemoryStream memStreamEncriptado = new MemoryStream();
                    try
                    {
                        PdfReader.unethicalreading = true;
                        PdfReader reader = new PdfReader(memStream.ToArray());
                        PdfStamper stamper = new PdfStamper(reader, memStreamEncriptado);
                        stamper.SetEncryption(Encoding.ASCII.GetBytes(entity.ASODNI), null, PdfWriter.ALLOW_PRINTING, PdfWriter.ENCRYPTION_AES_128 | PdfWriter.DO_NOT_ENCRYPT_METADATA);
                        stamper.Close();
                        reader.Close();
                    }
                    catch (Exception ex)
                    {
                        throw ex;
                    }
                    return File(memStreamEncriptado.ToArray(), "application/pdf", "EstadoCuenta.pdf");
                }
                else
                {
                    return File(memStream.ToArray(), "application/pdf", "EstadoCuenta.pdf");
                }
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                throw ex;
            }
        }
        [HttpPost]
        public string SustentoCompraDeuda()
        {
            try
            {
                string CODCOMDEUDET = ObjectUtil.GetStringOrEmpty(Request.Params["CODCOMDEUDET"]);
                string USUREG = ObjectUtil.GetStringOrEmpty(Request.Params["USUREG"]);

                //Obtiene la imagen convertida en pdf del cliente delphi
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
                //Actualizar imagenes
                string responJsonText = null;
                using (HttpClient httpClient = new HttpClient())
                {
                    
                    var content = new MultipartFormDataContent();
                    HttpContent fileContent = new ByteArrayContent(byteArray);
                    fileContent.Headers.ContentDisposition = new System.Net.Http.Headers.ContentDispositionHeaderValue("attachment") { Name = "filename", FileName = "archivopdf.pdf"};
                    content.Add(fileContent);

                    if (CODCOMDEUDET != null)
                    {
                        content.Add(new StringContent(CODCOMDEUDET), "CODCOMDEUDET");
                    }
                    if (USUREG != null)
                    {
                        content.Add(new StringContent(USUREG), "USUREG");
                    }

                    HttpResponseMessage responseMessage = httpClient.PostAsync(Constantes.URL_UPLOAD_SUSTENTO_COMPRA_DEUDA, content).Result;
                    responseMessage.EnsureSuccessStatusCode();
                    responJsonText = responseMessage.Content.ReadAsStringAsync().Result;
                    responseMessage.Dispose();
                    httpClient.Dispose();
                }
                return responJsonText;
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                return ExceptionUtil.ExceptionJson(ex);
            }
        }
        [HttpGet]
        public void VisualizarSustentoCompraDeuda()
        {
            try
            {
                SIO_COMPRA_DEUDA_DET obj = new SIO_COMPRA_DEUDA_DET();
                obj.CODCOMDEUDET = ObjectUtil.GetIntOrNull(Request.Params["CODCOMDEUDET"]);
                HttpClienteCustom httpCliente = new HttpClienteCustom();

                MemoryStream memoryStream = httpCliente.HttpClienteMemoryStream(Constantes.URL_DOWNLOAD_SUSTENTO_COMPRA_DEUDA, obj);
                Response.Clear();
                Response.ContentType = "application/pdf";
                Response.AddHeader("Content-Disposition", string.Format("inline;filename={0}", "archivo.pdf"));
                Response.BinaryWrite(memoryStream.ToArray());
            }catch(Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                Response.Clear();
                Response.Write(ExceptionUtil.ExceptionJson(ex));
            }
        }
        [HttpGet]
        public void prueba(RequestDocumentoCredito obj)
        {
            HttpClienteCustom httpcliente = new HttpClienteCustom();
            string json_credito = httpcliente.HttpCliente(Constantes.URL_OBTENER_CREDITO, obj);
            List<CreditoEntity> list = JsonConvert.DeserializeObject<List<CreditoEntity>>(json_credito);

            CreditoEntity entity = null;
            if (list != null && list.Count > 0)
            {
                entity = list[0];
            }

            string json_cronograma = httpcliente.HttpCliente(Constantes.URL_OBTENER_CRONOGRAMA, obj);
            List<CronogramaEntity> cronograma = JsonConvert.DeserializeObject<List<CronogramaEntity>>(json_cronograma);
            CronogramaEntity cron = null;
            if (cronograma != null && cronograma.Count > 0)
            {
                cron = cronograma[0];
            }

            DocumentoHojaResumenWebV2 documentoHojaResumen = new DocumentoHojaResumenWebV2();
            MemoryStream memStreamHojaResumen = documentoHojaResumen.crearHojaResumen(entity,cronograma, false);

            Response.Clear();
            Response.ContentType = "application/pdf";
            Response.AddHeader("Content-Disposition", string.Format("inline;filename={0}", "archivo.pdf"));
            Response.BinaryWrite(memStreamHojaResumen.ToArray());
        }
		
		[HttpPost]
        public FileContentResult constanciaNoAdeudo(RequestConstancia obj)
        {
            try
            {
                string Authorization = Request.Headers["Authorization"];
                string Origin = Request.Headers["Origin"];
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                //obtener datos del docente y dato del credito
                HttpClienteCustom httpcliente = new HttpClienteCustom();
                List<RequestConstancia> list = httpcliente.HttpCliente<List<RequestConstancia>>(Constantes.URL_GET_DATOS_CREDITO, obj,Authorization,Origin);
                RequestConstancia entidad = new RequestConstancia();
                entidad = list[0];
                entidad.NROCONSTANCIA = obj.NROCONSTANCIA;
                DocumentoCartaNoAdeudo documento = new DocumentoCartaNoAdeudo();

                MemoryStream ms = documento.crearCartaNoAdeudoPdf(entidad);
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
        public FileContentResult obtenerDocumentacionCredito(RequestTipoDocCredito obj) {
            MemoryStream memoryStream;
            string filename = "DM_CRE_" + obj.CREDID;
            try
            {
                string Authorization = Request.Headers["Authorization"];
                string Origin = Request.Headers["Origin"];
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                if (obj.ENBLANCO)
                {
                    DocumentacionUtil documentacionUtil = new DocumentacionUtil();
                    RequestReconocimientoFacial request_credito = new RequestReconocimientoFacial();
                    request_credito.ASOID = obj.ASOID;
                    request_credito.CREDID = obj.CREDID;
                    documentacionUtil.GenerarDocumentosCreditoFileDigital(request_credito, false, out memoryStream,false);
                }
                else
                {
                    obj.CODTIPDOC = "07";
                    HttpClienteCustom httpCliente = new HttpClienteCustom();
                    memoryStream = httpCliente.HttpClienteMemoryStream(Constantes.URL_OBTENER_DOCUMENTOS_CREDITO_TIPO, obj);
                }
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                return null;
            }
            return File(memoryStream.ToArray(), "application/pdf", filename + ".pdf");
        }
        [HttpPost]
        public string listarDocumentosCreditos(RequestTipoDocCredito obj)
        {
            string json = "";
            try
            {
                string Authorization = Request.Headers["Authorization"];
                string Origin = Request.Headers["Origin"];
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                HttpClienteCustom httpCliente = new HttpClienteCustom();
                json = httpCliente.HttpCliente(Constantes.URL_LISTAR_DOCUMENTOS_CREDITO, obj);

            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                return null;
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
                string Authorization = Request.Headers["Authorization"];
                string Origin = Request.Headers["Origin"];
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                HttpClienteCustom httpCliente = new HttpClienteCustom();
                json = httpCliente.HttpCliente(Constantes.URL_OBTENERCREDITO, obj);

            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                return null;
            }
            return json;
        }

        [HttpPost]
        public FileContentResult obtenerDocumentacionCreditoxTipoDoc(RequestTipoDocCredito obj)
        {
            MemoryStream memoryStream;
            string filename = "DM_CRE_" + obj.CREDID + "_" + obj.CODTIPDOC;
            try
            {
                string Authorization = Request.Headers["Authorization"];
                string Origin = Request.Headers["Origin"];
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                HttpClienteCustom httpCliente = new HttpClienteCustom();
                memoryStream = httpCliente.HttpClienteMemoryStream(Constantes.URL_OBTENER_DOCUMENTOS_CREDITO_TIPO, obj);

            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                return null;
            }
            return File(memoryStream.ToArray(), "application/pdf", filename + ".pdf");
        }

        
        [HttpGet]
        public void obtenerDocumentoPlanillaCompraDeuda(RequestAgendamiento obj)
        {
            MemoryStream memoryStream;
            string filename = "Compra_Deuda_planilla";
            string json = "";
            try
            {
                
                Task.Run(() =>{log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));});
                HttpClienteCustom httpCliente = new HttpClienteCustom();
                json = httpCliente.HttpCliente(Constantes.URL_LISTAR_AGENDAMIENTO_COMPRA_DEUDA, obj);
                ResponseAgendamiento response = JsonConvert.DeserializeObject<ResponseAgendamiento>(json);


                memoryStream = DocumentoPlanillaCompraDeuda.crearPlanillaAgendamiento(response);
                Response.Clear();
                Response.ContentType = "application/pdf";
                Response.AddHeader("Content-Disposition", string.Format("inline;filename={0}", filename + ".pdf"));
                Response.BinaryWrite(memoryStream.ToArray());
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                Response.Clear();
                Response.Write(ExceptionUtil.ExceptionJson(ex));
            }
           
        }

        [HttpGet]
        public void GetInformeDesembolso(RequestInformeDesembolso obj)
        {
            MemoryStream memoryStream;
            string filename = "Informe_Desembolso";
            string json = "";
            try
            {

                Task.Run(() => { log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented)); });
                HttpClienteCustom httpCliente = new HttpClienteCustom();
                memoryStream = httpCliente.HttpClienteMemoryStream(Constantes.URL_DESCARGAR_INFORME_DESEMBOLSO, obj);
                
                Response.Clear();
                Response.ContentType = "application/pdf";
                Response.AddHeader("Content-Disposition", string.Format("inline;filename={0}", filename + ".pdf"));
                Response.BinaryWrite(memoryStream.ToArray());
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                Response.Clear();
                Response.Write(ExceptionUtil.ExceptionJson(ex));
            }

        }

        /// <summary>
        /// Metodo HTTP POST, Lista las compras de deuda con tipo de desembolso CHEQUE CD para la autorización de recojo de cheques
        /// </summary>
        /// <param name="obj">RequestAutoRecoCheque</param>
        /// <returns>Cadena de texto en formato application/json</returns>
        [HttpGet]
        public void listarAutorizacionRecojoCheques(RequestAutoRecoCheque obj)
        {
            MemoryStream memoryStream;
            string filename = "Autorización_Recojo_Cheques_CD";
            string json = "";
            AutorizacionRecojoCheque data = null;
            try
            {
               
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                HttpClienteCustom httpCliente = new HttpClienteCustom();
                json = httpCliente.HttpCliente(Constantes.URL_AUTORIZACION_RECOJO_CHEQUES, obj);
                data = JsonConvert.DeserializeObject<AutorizacionRecojoCheque>(json);

                DocumentoAutorizacionRecojoCheque doc = new DocumentoAutorizacionRecojoCheque();
                memoryStream = doc.crear(data);
                Response.Clear();
                Response.ContentType = "application/pdf";
                Response.AddHeader("Content-Disposition", string.Format("inline;filename={0}", filename + ".pdf"));
                Response.BinaryWrite(memoryStream.ToArray());

            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                Response.Clear();
                Response.Write(ExceptionUtil.ExceptionJson(ex));
            }
        }

        [HttpPost]
        public JsonResult validacionFacial()
        {
            FacialResponse fac = null;
            try {
                string Authorization = Request.Headers["Authorization"];
                string Origin = Request.Headers["Origin"];
                string capturaFacial = "";
                string asodni = ObjectUtil.GetStringOrEmpty(Request.Params["asodni"]);
                string usureg = ObjectUtil.GetStringOrEmpty(Request.Params["usureg"]);
                string codapli = ObjectUtil.GetStringOrEmpty(Request.Params["codapli"]);
                string mobile = ObjectUtil.GetStringOrEmpty(Request.Params["mobile"]);
                string phone = ObjectUtil.GetStringOrEmpty(Request.Params["phone"]);
                decimal? codarecarcons = ObjectUtil.GetDecimalOrNull(Request.Params["codarecarcons"]);
                string dispositivo = ObjectUtil.GetStringOrEmpty(Request.Params["dispositivo"]);
                string latitude = ObjectUtil.GetStringOrEmpty(Request.Params["latitude"]);
                string longitude = ObjectUtil.GetStringOrEmpty(Request.Params["longitude"]);
                string os = ObjectUtil.GetStringOrEmpty(Request.Params["os"]);
                string table = ObjectUtil.GetStringOrEmpty(Request.Params["table"]);
                string ua = ObjectUtil.GetStringOrEmpty(Request.Params["ua"]);
                string useragent = ObjectUtil.GetStringOrEmpty(Request.Params["useragent"]);
                string codopcion = ObjectUtil.GetStringOrEmpty(Request.Params["codopcion"]);

                var request = System.Web.HttpContext.Current.Request;
                if (request.Files.Count > 0)
                {
                    int i = 0;
                    foreach (string file in request.Files)
                    {
                        HttpPostedFile postedFile = request.Files[i];
                        if (!postedFile.FileName.Trim().Equals(""))
                        {
                            byte[] byteArray = new byte[postedFile.InputStream.Length + 1];
                            postedFile.InputStream.Read(byteArray, 0, byteArray.Length);
                            capturaFacial = Convert.ToBase64String(byteArray, 0, byteArray.Length);
                        }
                        i = i + 1;
                    }
                }

                FacialRequest obj = new FacialRequest();
                obj.nuDni = asodni;
                obj.CORTAR = false;
                obj.USUREG = usureg;
                obj.CODAPLI = codapli;
                obj.capturaFacial = capturaFacial;
                obj.PROCESO = 1;
                obj.MOBILE = mobile;
                obj.PHONE = phone;
                obj.CODARECARCONS = codarecarcons;
                obj.DISPOSITIVO = dispositivo;
                obj.LATITUDE = latitude;
                obj.LONGITUDE = longitude;
                obj.OS = os;
                obj.TABLET = table;
                obj.UA = ua;
                obj.USERAGENT = useragent;
                obj.CODOPCION = codopcion;

                HttpClienteCustom httpcliente = new HttpClienteCustom();
                if (ConfigurationManager.AppSettings.Get("PRODUCCION_BIO_FACIAL").Equals("S"))
                {
                    fac = httpcliente.HttpCliente<FacialResponse>(Constantes.URL_VERIFICAR_FACIAL, obj, Authorization, Origin);
                }
                else
                {
                    fac = new FacialResponse();
                    fac.IDENTIFICACION = true;
                    fac.CODBIOFACIAL = 810.0M;
                    fac.FECREG = "23/10/2020 11:00:11";
                    fac.TOKEN = "Y7YI1XPK04P4I$P$PXPP7";
                }
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                fac = new FacialResponse() {ICONO=-1,MENSAJE ="Ocurrió un error al realizar la validación facial en RENIEC.", ERROR=ex.Message };
            }
            return Json(fac);
        }


        /// <summary>
        /// Genera los documentos para la solicitud de afiliacion - Firma eletrónica DMMóvil
        /// Firma electrónica
        /// </summary>
        /// <returns></returns>
        [HttpPost]
        public string generarDocsAfiliacionBiometrica(RequestAfiliacionBiometrica obj)
        {
            ResponseReconocimiento respuesta = new ResponseReconocimiento();
            try
            {
                string Authorization = Request.Headers["Authorization"];
                string Origin = Request.Headers["Origin"];
 
                string token = "";
                string fecemidoc = "";
                string fecexpdoc = "";
                string flgnocaduca = "";
                string flgvalidoreniec = "";
                
                string procesofinal = null;
                HttpClienteCustom httpcliente = new HttpClienteCustom();
               
                string URL_SERVER = ConfigurationManager.AppSettings.Get("URL_SERVER");
               
                //Obtener los datos del asociado para la creación de los documentos
                RequestAsodni reqAsociado = new RequestAsodni();
                reqAsociado.ASODNI = obj.asodni;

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
                    respuesta.MENSAJE = "PROBLEMAS AL OBTENER LA FOTO";
                    return JsonConvert.SerializeObject(respuesta, Formatting.Indented);
                }

                if (obj.fac != null && obj.fac.IDENTIFICACION)
                {
                
                    byte[] bytes_foto = null;
                    try
                    {
                        string URL_SERVICE_BIO = ConfigurationManager.AppSettings.Get("SERVICE_BIO");
                        string URL_OBTENER_FOTO = URL_SERVICE_BIO + "/Reniec/ObtenerFotoReniec";
                        HttpClient httpClientx = new HttpClient();
                        HttpRequestMessage requestMessagex = new HttpRequestMessage(HttpMethod.Post, httpClientx.BaseAddress);
                        requestMessagex.Content = new StringContent(JsonConvert.SerializeObject(obj.fac, Formatting.Indented), System.Text.Encoding.UTF8, "application/json");
                        requestMessagex.Content.Headers.ContentType = new MediaTypeHeaderValue("application/json");

                        HttpResponseMessage responseMessagex = httpClientx.PostAsync(URL_OBTENER_FOTO, requestMessagex.Content).Result;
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
                        respuesta.MENSAJE = "PROBLEMAS AL OBTENER LA FOTO";
                        return JsonConvert.SerializeObject(respuesta, Formatting.Indented); ;
                    }

                    PrevisionEntity entity = new PrevisionEntity();
                    entity.FOTO = bytes_foto;
                    entity.TOKEN = obj.fac.TOKEN;
                    entity.FECREG_FIRMA_BIO = obj.fac.FECREG;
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
                    entity.CELULAR = (obj.celular != null ? obj.celular : "");
                    entity.CORREO = (obj.correo != null ? obj.correo : "");
                    entity.NOMCENEDU = (apo201.nomcenedu != null ? apo201.nomcenedu : "");
                    entity.ASOFRESNOM = (apo201.asofresnom != null ? apo201.asofresnom : "");
                    entity.ASORESNOM = (apo201.asoresnom != null ? apo201.asoresnom : "");
                    entity.ASOANIORESNOM = (apo201.ASOANIORESNOM != null ? apo201.ASOANIORESNOM : "");
                    entity.LPDP = (obj.lpdp != null ? obj.lpdp : "N");
                    entity.FECAUTDESAPO = (apo201.FECAUTDESAPO != null ? apo201.FECAUTDESAPO : "");
                    entity.CODPRODUCTO = obj.codproducto;
                    entity.DESREFVIV = apo201.ASODIR_REFERENCIA;


                    DocumentoPrevisionAutorizacionDescuento documentoAutorizacionDescuento = new DocumentoPrevisionAutorizacionDescuento();
                    MemoryStream menStreamAutoDesc = documentoAutorizacionDescuento.crearAutorizacionDescuentoPdf(entity, "SI");

                    DocumentoPrevisionDeclaracionAsociadoV2 documentoDeclaracionAsociado = new DocumentoPrevisionDeclaracionAsociadoV2();
                    MemoryStream memStreamDeclaracion = documentoDeclaracionAsociado.crearDeclaracionAsociadoPdf(entity, "SI");

                    if (procesofinal == null)
                    {
                        procesofinal = "BIOFACIAL";
                    }

                    var content = new MultipartFormDataContent();
                    content.Add(new StringContent(obj.asodni), "asodni");
                    content.Add(new StringContent(obj.fac.TOKEN), "token");
                    content.Add(new StringContent(apo201.asonomdni), "nombres");
                    content.Add(new StringContent(apo201.asoapepatdni + " " + apo201.asoapematdni), "apellidos");
                    content.Add(new StringContent((obj.celular != null ? obj.celular : "")), "celular");
                    content.Add(new StringContent((obj.correo != null ? obj.correo : "")), "correo");
                    content.Add(new StringContent((fecemidoc != null ? fecemidoc : "")), "fecemidoc");
                    content.Add(new StringContent(fecexpdoc != null ? fecexpdoc : ""), "fecexpdoc");
                    content.Add(new StringContent(flgnocaduca != null ? flgnocaduca : ""), "flgnocaduca");
                    content.Add(new StringContent(flgvalidoreniec != null ? flgvalidoreniec : ""), "flgvalidoreniec");
                    content.Add(new StringContent(procesofinal), "procesofinal");
                    content.Add(new StringContent(obj.usureg), "usuario");
                    content.Add(new StringContent(obj.fac.CODBIOFACIAL.ToString()), "codbiofacial");
                    content.Add(new StringContent(procesofinal.Equals("BIOFACIAL") ? "G" : "L"), "origen");
                    content.Add(new StringContent(token), "sfe_token");
                    content.Add(new StringContent("9"), "canal");
                    content.Add(new StringContent(obj.longitude), "longitude");
                    content.Add(new StringContent(obj.latitude), "latitude");
                    content.Add(new StringContent(obj.lpdp), "LPDP");

                    HttpContent fileContent = new ByteArrayContent(menStreamAutoDesc.ToArray());
                    fileContent.Headers.ContentDisposition = new System.Net.Http.Headers.ContentDispositionHeaderValue("attachment") { Name = "file_autorizacion_descuento", FileName = "autorizacion_descuento_" + obj.asodni + ".pdf" };
                    content.Add(fileContent);

                    fileContent = new ByteArrayContent(memStreamDeclaracion.ToArray());
                    fileContent.Headers.ContentDisposition = new System.Net.Http.Headers.ContentDispositionHeaderValue("attachment") { Name = "file_declaracion_asociado", FileName = "declaracion_asociado_" + obj.asodni + ".pdf" };
                    content.Add(fileContent);


                    using (httpClient = new HttpClient())
                    {
                        string URL_PROCESAR_DIGITAL = URL_SERVER + "/Documentos/procesardocumentodigitalPrevision";

                        responseMessage = httpClient.PostAsync(URL_PROCESAR_DIGITAL, content).Result;
                        responseMessage.EnsureSuccessStatusCode();
                        string responJsonText = responseMessage.Content.ReadAsStringAsync().Result;
                        responseMessage.Dispose();
                        httpClient.Dispose();
                        MensajeSolicitudAfiliacion men = JsonConvert.DeserializeObject<MensajeSolicitudAfiliacion>(responJsonText);
                        respuesta.ICONO = men.ICONO;
                        respuesta.MENSAJE = men.MENSAJE;   
                        respuesta.CODSOL = men.CODSOL;
                    }
                }
                else
                {
                    respuesta.ICONO = -1;
                    respuesta.MENSAJE = "No se pudo identificar al docente.";
                }
            }
            catch (Exception ex)
            {
                string error = ex.Message.Replace("'", "").Replace("\n", "").Replace("\t", "").Replace("\r", "");
                respuesta.MENSAJE = error;
            }
            return JsonConvert.SerializeObject(respuesta, Formatting.Indented);
        }

        [HttpGet]
        public void getLpdpPDf(RequestAsociado obj)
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
                List<CreditoEntity> List = JsonConvert.DeserializeObject<List<CreditoEntity>>(json_apo201);
                CreditoEntity prevision = new CreditoEntity();
                prevision = List[0];
                DocumentoLPDP documento = new DocumentoLPDP();
                ms = documento.crearLpdpPdf(prevision, obj.digital);

                Response.Clear();
                Response.ContentType = "application/pdf";
                Response.AddHeader("Content-Disposition", string.Format("inline;filename={0}", "Lpdp.pdf"));
                Response.BinaryWrite(ms.ToArray());
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
            }
        }

    }
}
