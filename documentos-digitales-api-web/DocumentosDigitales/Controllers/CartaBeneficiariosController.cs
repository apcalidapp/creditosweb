using DocumentosDigitales.Filter;
using DocumentosDigitales.Models;
using iTextSharp.text;
using iTextSharp.text.pdf;
using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.Configuration;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Net.Http;
using System.Threading.Tasks;
using System.Web;
using System.Web.Mvc;

namespace DocumentosDigitales.Controllers
{
    [Authorization]
    public class CartaBeneficiariosController : Controller
    {
        readonly log4net.ILog log = log4net.LogManager.GetLogger(
            System.Reflection.MethodBase.GetCurrentMethod().DeclaringType
        );
        // GET: CartaBeneficiarios
        [HttpPost]
        public string ReconocimientoFacialApp(RequestCartaBeneficiarios obj)
        {
            ResponseReconocimiento respuesta = new ResponseReconocimiento();
            try
            {
                // Validar que no exista solicitud de credito biofacial creada.
                HttpClienteCustom httpClientcustom = new HttpClienteCustom();
                string jsonVal = httpClientcustom.HttpCliente(Constantes.URL_VALIDA_CARTABEN_BIOFACIAL, obj);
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
                    msj.MENSAJE = "Ya generó los documentos";
                    return JsonConvert.SerializeObject(msj, Formatting.Indented);
                }


                HttpClienteCustom httpCliente  = new HttpClienteCustom();
                decimal total_intento = 0;

                CRE_TABLA_PARAMETRO request_parametro = new CRE_TABLA_PARAMETRO();
                request_parametro.OPCION = "2";
                request_parametro.CODTAB = "E";
                request_parametro.CODDET = "1";
                string json_param = httpCliente.HttpCliente(Constantes.URL_OBTENER_PARAMETRO_GENERAL, request_parametro);
                List<CRE_TABLA_PARAMETRO> lista_parametros = JsonConvert.DeserializeObject<List<CRE_TABLA_PARAMETRO>>(json_param);
                if (lista_parametros != null && lista_parametros.Count > 0)
                {
                    CRE_TABLA_PARAMETRO parametro = lista_parametros[0];
                    if (parametro.MENSAJE != null)
                    {
                        throw new Exception(parametro.MENSAJE);
                    }
                    total_intento = ObjectUtil.GetDecimal(parametro.VALNUM1);
                }

                FacialResponse fac = null;
                if (ConfigurationManager.AppSettings.Get("PRODUCCION_BIO_FACIAL").Equals("S"))
                {
                    string json_facial = httpCliente.HttpCliente(Constantes.URL_VERIFICAR_FACIAL, obj);
                    fac = JsonConvert.DeserializeObject<FacialResponse>(json_facial);
                }
                else
                {
                    fac = new FacialResponse();
                    fac.IDENTIFICACION = true;
                    fac.CODBIOFACIAL = 392;
                    fac.FECREG = "01/12/2020 10:00:11";
                    fac.TOKEN = "EF8C1C77740E6DDE";
                }

                if (fac != null && fac.IDENTIFICACION)
                {
                    string json_guardar = grabarintento(obj);
                    ResponseIntento obj_intento = JsonConvert.DeserializeObject<ResponseIntento>(json_guardar);
                    if (obj_intento != null && obj_intento.MENSAJE != null)
                    {
                        throw new Exception(obj_intento.MENSAJE);
                    }

                    byte[] bytes_foto = null;
                    try
                    {
                        MemoryStream _ms = httpCliente.HttpClienteMemoryStream(Constantes.URL_OBTENER_FOTO, fac);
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
                        throw new Exception("PROBLEMAS AL OBTENER LA FOTO");
                    }

                    //Obtener cabecera y detalle para crear el documento
                    CartaBeneficiariosCabEntity objCartaBeneficiario = new CartaBeneficiariosCabEntity();
                    List<CartaBeneficiariosDetEntity> ListaBen = null;

                    //Cabecera getBeneficiarios
                    string jsonCab = httpCliente.HttpCliente(Constantes.URL_OBTENER_CARTA_BENEFICIARIO, obj);
                    List<CartaBeneficiariosCabEntity> listCab = JsonConvert.DeserializeObject<List<CartaBeneficiariosCabEntity>>(jsonCab);
                    objCartaBeneficiario = listCab[0];
                    objCartaBeneficiario.CORREO = objCartaBeneficiario.CORREO.Trim().ToUpper();

                    //Detalle getBeneficiarios
                    string jsonDet = httpCliente.HttpCliente(Constantes.URL_OBTENER_BENEFICIARIOS_CARTA_BEN, obj);
                    ListaBen = JsonConvert.DeserializeObject<List<CartaBeneficiariosDetEntity>>(jsonDet);

                    objCartaBeneficiario.FOTO = bytes_foto;
                    objCartaBeneficiario.TOKEN = fac.TOKEN;
                    objCartaBeneficiario.FECREG_FIRMA_BIO = fac.FECREG;
                    objCartaBeneficiario.INDENTIFIACION = fac.IDENTIFICACION;

                    DocumentoCartaBeneficiarios documentoCartaBeneficiariosLlenoF = new DocumentoCartaBeneficiarios();
                    MemoryStream memStream = documentoCartaBeneficiariosLlenoF.crearCartaBeneficiariosPdf(objCartaBeneficiario, ListaBen);

                    var content = new MultipartFormDataContent();
                    if(ObjectUtil.GetStringOrNull(obj.nuDNI)!=null)
                        content.Add(new StringContent(ObjectUtil.GetStringOrNull(obj.nuDNI)), "ASODNI");
                    if (ObjectUtil.GetDecimalOrNull(obj.CODCARBEN) != null)
                        content.Add(new StringContent(ObjectUtil.GetStringOrNull(obj.CODCARBEN)), "CODCARBEN");
                    if (ObjectUtil.GetDecimalOrNull(fac.CODBIOFACIAL) != null)
                        content.Add(new StringContent(ObjectUtil.GetStringOrNull(fac.CODBIOFACIAL)), "CODBIOFACIAL");
                    if (ObjectUtil.GetStringOrNull(fac.TOKEN) != null)
                        content.Add(new StringContent(ObjectUtil.GetStringOrNull(fac.TOKEN)), "TOKEN");
                    content.Add(new StringContent("BIOFACIAL"), "PROCESOFINAL");

                    HttpContent fileContent = new ByteArrayContent(memStream.ToArray());
                    fileContent.Headers.ContentDisposition = new System.Net.Http.Headers.ContentDispositionHeaderValue("attachment") { Name = "file_cb_pdf", FileName = "archivopdf.pdf" };
                    content.Add(fileContent);

                    using (HttpClient httpClient = new HttpClient())
                    {
                        HttpResponseMessage responseMessagei = httpClient.PostAsync(Constantes.URL_ACTUALIZAR_DOCUMENTO_CARTA_BEN, content).Result;
                        responseMessagei.EnsureSuccessStatusCode();
                        string responJsonText = responseMessagei.Content.ReadAsStringAsync().Result;//PROCESO FINALIZADO CORECTAMENTE
                        responseMessagei.Dispose();
                        httpClient.Dispose();
                        return responJsonText;
                    }
                }
                else
                {
                    string json_guardar = grabarintento(obj);
                    int intentos=0;
                    ResponseIntento obj_intento = JsonConvert.DeserializeObject<ResponseIntento>(json_guardar);
                    if (obj_intento != null && obj_intento.MENSAJE != null)
                    {
                        return JsonConvert.SerializeObject(respuesta, Formatting.Indented);
                        
                    }
                    intentos = Convert.ToInt16(total_intento - obj_intento.NROINTENTO);
                    if (intentos == 0)
                    {
                        Task.Run(() =>
                        {
                            try
                            {
                                string jsonCab = httpCliente.HttpCliente(Constantes.URL_OBTENER_CARTA_BENEFICIARIO, obj);
                                List<CartaBeneficiariosCabEntity> listCab = JsonConvert.DeserializeObject<List<CartaBeneficiariosCabEntity>>(jsonCab);
                                CartaBeneficiariosCabEntity objCartaBeneficiario = listCab[0];

                                string url_service_sms = ConfigurationManager.AppSettings.Get("SERVICE_SMS");
                                using (HttpClient httpClientx = new HttpClient())
                                {
                                    if (objCartaBeneficiario.CELULAR != null && !objCartaBeneficiario.CELULAR.Equals(""))
                                    {
                                        string sms = "Maestra(o) " + objCartaBeneficiario.ASOAPENOM + ", El proceso de registro de la Carta de Beneficiarios no ha sido culminado, en breve nos comunicaremos con usted. ";
                                        if (sms.Length > 160)
                                        {
                                            sms = sms.Substring(0, 160);
                                        }
                                        FormUrlEncodedContent encodedContent = new FormUrlEncodedContent(new[]{
                                                new KeyValuePair<string, string>("celular", objCartaBeneficiario.CELULAR),
                                                new KeyValuePair<string, string>("mensaje", sms)
                                            });
                                        var responseMessagex = httpClientx.PostAsync(url_service_sms, encodedContent).Result;
                                        responseMessagex.EnsureSuccessStatusCode();
                                        string responJsonTextx = responseMessagex.Content.ReadAsStringAsync().Result;
                                        responseMessagex.Dispose();
                                        httpClientx.Dispose();
                                    }
                                }
                            }catch(Exception ex)
                            {
                                ExceptionUtil.GrabarError(ex);
                            }
                        });
                        Task.Run(() =>
                        {
                            try
                            {
                                string jsonCab = httpCliente.HttpCliente(Constantes.URL_OBTENER_CARTA_BENEFICIARIO, obj);
                                List<CartaBeneficiariosCabEntity> listCab = JsonConvert.DeserializeObject<List<CartaBeneficiariosCabEntity>>(jsonCab);
                                CartaBeneficiariosCabEntity objCartaBeneficiario = listCab[0];

                                if (objCartaBeneficiario.CORREO != null && !objCartaBeneficiario.CORREO.Equals(""))
                                {
                                    RequestCorreoCincoIntentosFallidos objCorreo = new RequestCorreoCincoIntentosFallidos()
                                    {
                                        ASOAPENOM = objCartaBeneficiario.ASOAPENOM,
                                        CORREO = objCartaBeneficiario.CORREO
                                    };
                                    HttpClienteCustom httpClient = new HttpClienteCustom();
                                    httpClient.HttpCliente(Constantes.URL_ENVIAR_CORREO_CINCO_INTENTOS_FALLIDOS, objCorreo, null);
                                }
                            }
                            catch (Exception ex) { ExceptionUtil.GrabarError(ex); }
                        });
                    }

                    string strin_intento = "";
                    if (intentos == 1)
                        strin_intento = intentos + " INTENTO";
                    else
                        strin_intento = intentos + " INTENTOS";
                    respuesta.MENSAJE = "IDENTIFICACIÓN INCORRECTA, TE QUEDA " + strin_intento;
                    respuesta.INTENTO = intentos;
                    respuesta.INTENTOFALTANTE = intentos;
                    return JsonConvert.SerializeObject(respuesta, Formatting.Indented);
                }
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                return ExceptionUtil.ExceptionJson(ex);
            }
        }
        [HttpPost]
        public string ActualizarDocumentoCartaBeneficiario()
        {
            try
            {
                //Parametros
                string CODCARBEN = "";
                if (Request.Params["CODCARBEN"] != null)
                    CODCARBEN = Request.Params["CODCARBEN"].ToString();

                string ASODNI = "";
                if (Request.Params["ASODNI"] != null)
                    ASODNI = Request.Params["ASODNI"].ToString();

                //Obteniendo imagenes
                var request = System.Web.HttpContext.Current.Request;

                int i = 0;
                MemoryStream ms_dni = null;
                MemoryStream ms_dni2 = null;
                MemoryStream ms_cb = null;
                MemoryStream ms_cb2 = null;

                foreach (string file in request.Files)
                {
                    HttpPostedFile postedFile = request.Files[i];
                    if (!postedFile.FileName.Trim().Equals(""))
                    {
                        byte[] Bytes = new byte[postedFile.InputStream.Length + 1];
                        postedFile.InputStream.Read(Bytes, 0, Bytes.Length);

                        iTextSharp.text.Rectangle pageSize = null;
                        using (Bitmap srcImage = new Bitmap(postedFile.InputStream))
                        {
                            pageSize = new iTextSharp.text.Rectangle(0, 0, srcImage.Width, srcImage.Height);
                        }
                        if (file.Equals("file_dni"))
                        {
                            using (ms_dni = new MemoryStream())
                            {
                                var document = new iTextSharp.text.Document(pageSize, 0, 0, 0, 0);
                                iTextSharp.text.pdf.PdfWriter.GetInstance(document, ms_dni).SetFullCompression();
                                document.Open();
                                var image = iTextSharp.text.Image.GetInstance(Bytes);
                                document.Add(image);
                                document.Close();
                            }
                        }
                        if (file.Equals("file_dni2"))
                        {
                            using (ms_dni2 = new MemoryStream())
                            {
                                var document = new iTextSharp.text.Document(pageSize, 0, 0, 0, 0);
                                iTextSharp.text.pdf.PdfWriter.GetInstance(document, ms_dni2).SetFullCompression();
                                document.Open();
                                var image = iTextSharp.text.Image.GetInstance(Bytes);
                                document.Add(image);
                                document.Close();
                            }
                        }
                        if (file.Equals("file_cb"))
                        {
                            using (ms_cb = new MemoryStream())
                            {
                                var document = new iTextSharp.text.Document(pageSize, 0, 0, 0, 0);
                                iTextSharp.text.pdf.PdfWriter.GetInstance(document, ms_cb).SetFullCompression();
                                document.Open();
                                var image = iTextSharp.text.Image.GetInstance(Bytes);
                                document.Add(image);
                                document.Close();
                            }
                        }
                        if (file.Equals("file_cb2"))
                        {
                            using (ms_cb2 = new MemoryStream())
                            {
                                var document = new iTextSharp.text.Document(pageSize, 0, 0, 0, 0);
                                iTextSharp.text.pdf.PdfWriter.GetInstance(document, ms_cb2).SetFullCompression();
                                document.Open();
                                var image = iTextSharp.text.Image.GetInstance(Bytes);
                                document.Add(image);
                                document.Close();
                            }
                        }
                    }
                    i = i + 1;
                }
                //Unir paginas
                MemoryStream dni_pdf = unirPaginas(ms_dni, ms_dni2);
                MemoryStream cb_pdf = unirPaginas(ms_cb, ms_cb2);
                MemoryStream total_pdf = unirPaginasTotal(ms_dni, ms_dni2, ms_cb, ms_cb2);
                using (HttpClient httpClient = new HttpClient())
                {
                    var content = new MultipartFormDataContent();
                    HttpContent fileContent = new ByteArrayContent(dni_pdf.ToArray());
                    fileContent.Headers.ContentDisposition = new System.Net.Http.Headers.ContentDispositionHeaderValue("attachment") { Name = "file_dni_pdf", FileName = "archivopdf.pdf" };
                    content.Add(fileContent);

                    fileContent = new ByteArrayContent(cb_pdf.ToArray());
                    fileContent.Headers.ContentDisposition = new System.Net.Http.Headers.ContentDispositionHeaderValue("attachment") { Name = "file_cb_pdf", FileName = "archivopdf.pdf" };
                    content.Add(fileContent);

                    fileContent = new ByteArrayContent(total_pdf.ToArray());
                    fileContent.Headers.ContentDisposition = new System.Net.Http.Headers.ContentDispositionHeaderValue("attachment") { Name = "file_total_pdf", FileName = "archivopdf.pdf" };
                    content.Add(fileContent);

                    var values = new[]{
                       new KeyValuePair<string, string>("ASODNI", ASODNI),
                       new KeyValuePair<string, string>("CODCARBEN", CODCARBEN),
                       new KeyValuePair<string, string>("PROCESOFINAL", "REGULAR")
                    };

                    foreach (var keyValuePair in values)
                    {
                        content.Add(new StringContent(keyValuePair.Value), keyValuePair.Key);
                    }
                    HttpResponseMessage responseMessage = httpClient.PostAsync(Constantes.URL_ACTUALIZAR_DOCUMENTO_CARTA_BEN, content).Result;
                    responseMessage.EnsureSuccessStatusCode();
                    string responJsonText = responseMessage.Content.ReadAsStringAsync().Result;
                    responseMessage.Dispose();
                    httpClient.Dispose();
                    return responJsonText;
                }
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                return ExceptionUtil.ExceptionJson(ex);
            }
        }
        private MemoryStream unirPaginas(MemoryStream ms1, MemoryStream ms2)
        {
            //Unir las imagenes obtenidas del delphi                                        
            Document document_xx = null;
            PdfReader reader_xx = null;
            int numberOfPages_xx = 0;
            PdfCopy writer_xx = null;
            MemoryStream memStream = new MemoryStream();

            //Pagina 1
            if (ms1 != null)
            {
                byte[] pdfimagen01 = ms1.ToArray();
                if (pdfimagen01.Length > 0)
                {
                    reader_xx = new PdfReader(pdfimagen01);
                    numberOfPages_xx = reader_xx.NumberOfPages;
                    if (document_xx == null)
                    {
                        document_xx = new Document(reader_xx.GetPageSizeWithRotation(1));
                        writer_xx = new PdfCopy(document_xx, memStream);
                        document_xx.Open();
                    }

                    PdfImportedPage page_xx;
                    for (int i = 0; i < numberOfPages_xx;)
                    {
                        ++i;
                        page_xx = writer_xx.GetImportedPage(reader_xx, i);
                        writer_xx.AddPage(page_xx);
                    }
                }
            }

            //Pagina 2
            if (ms2 != null)
            {
                byte[] pdfimagen02 = ms2.ToArray();
                if (pdfimagen02.Length > 0)
                {
                    reader_xx = new PdfReader(pdfimagen02);
                    numberOfPages_xx = reader_xx.NumberOfPages;
                    if (document_xx == null)
                    {
                        document_xx = new Document(reader_xx.GetPageSizeWithRotation(1));
                        writer_xx = new PdfCopy(document_xx, memStream);
                        document_xx.Open();
                    }
                    PdfImportedPage page_xx;
                    for (int i = 0; i < numberOfPages_xx;)
                    {
                        ++i;
                        page_xx = writer_xx.GetImportedPage(reader_xx, i);
                        writer_xx.AddPage(page_xx);
                    }
                }
            }

            if (ms1 != null || ms2 != null)
            {
                if (document_xx != null)
                    document_xx.Close();
            }


            return memStream;
        }
        private MemoryStream unirPaginasTotal(MemoryStream ms1, MemoryStream ms2, MemoryStream ms3, MemoryStream ms4)
        {
            //Unir las imagenes obtenidas del delphi                                        
            Document document_xx = null;
            PdfReader reader_xx = null;
            int numberOfPages_xx = 0;
            PdfCopy writer_xx = null;
            MemoryStream memStream = new MemoryStream();

            //Pagina 1
            if (ms1 != null)
            {
                byte[] pdfimagen01 = ms1.ToArray();
                if (pdfimagen01.Length > 0)
                {
                    reader_xx = new PdfReader(pdfimagen01);
                    numberOfPages_xx = reader_xx.NumberOfPages;
                    if (document_xx == null)
                    {
                        document_xx = new Document(reader_xx.GetPageSizeWithRotation(1));
                        writer_xx = new PdfCopy(document_xx, memStream);
                        document_xx.Open();
                    }

                    PdfImportedPage page_xx;
                    for (int i = 0; i < numberOfPages_xx;)
                    {
                        ++i;
                        page_xx = writer_xx.GetImportedPage(reader_xx, i);
                        writer_xx.AddPage(page_xx);
                    }
                }
            }

            //Pagina 2
            if (ms2 != null)
            {
                byte[] pdfimagen02 = ms2.ToArray();
                if (pdfimagen02.Length > 0)
                {
                    reader_xx = new PdfReader(pdfimagen02);
                    numberOfPages_xx = reader_xx.NumberOfPages;
                    if (document_xx == null)
                    {
                        document_xx = new Document(reader_xx.GetPageSizeWithRotation(1));
                        writer_xx = new PdfCopy(document_xx, memStream);
                        document_xx.Open();
                    }
                    PdfImportedPage page_xx;
                    for (int i = 0; i < numberOfPages_xx;)
                    {
                        ++i;
                        page_xx = writer_xx.GetImportedPage(reader_xx, i);
                        writer_xx.AddPage(page_xx);
                    }
                }
            }

            //Pagina 3
            if (ms3 != null)
            {
                byte[] pdfimagen03 = ms3.ToArray();
                if (pdfimagen03.Length > 0)
                {
                    reader_xx = new PdfReader(pdfimagen03);
                    numberOfPages_xx = reader_xx.NumberOfPages;
                    if (document_xx == null)
                    {
                        document_xx = new Document(reader_xx.GetPageSizeWithRotation(1));
                        writer_xx = new PdfCopy(document_xx, memStream);
                        document_xx.Open();
                    }
                    PdfImportedPage page_xx;
                    for (int i = 0; i < numberOfPages_xx;)
                    {
                        ++i;
                        page_xx = writer_xx.GetImportedPage(reader_xx, i);
                        writer_xx.AddPage(page_xx);
                    }
                }
            }

            //Pagina 4
            if (ms4 != null)
            {
                byte[] pdfimagen04 = ms4.ToArray();
                if (pdfimagen04.Length > 0)
                {
                    reader_xx = new PdfReader(pdfimagen04);
                    numberOfPages_xx = reader_xx.NumberOfPages;
                    if (document_xx == null)
                    {
                        document_xx = new Document(reader_xx.GetPageSizeWithRotation(1));
                        writer_xx = new PdfCopy(document_xx, memStream);
                        document_xx.Open();
                    }
                    PdfImportedPage page_xx;
                    for (int i = 0; i < numberOfPages_xx;)
                    {
                        ++i;
                        page_xx = writer_xx.GetImportedPage(reader_xx, i);
                        writer_xx.AddPage(page_xx);
                    }
                }
            }

            if (ms1 != null || ms2 != null || ms3 != null || ms4 != null)
            {
                if (document_xx != null)
                    document_xx.Close();
            }


            return memStream;
        }
        private string grabarintento(RequestCartaBeneficiarios obj)
        {
            HttpClienteCustom httpcliente = new HttpClienteCustom();
            return httpcliente.HttpCliente(Constantes.URL_GRABAR_INTENTO_CARTA_BENEFICIARIOS, obj);
        }
        [HttpPost]
        public FileContentResult ObtenerCartaPDF(CartaBeneficiariosCabEntity obj)
        {
            try
            {
                MemoryStream stream = null; 
                if (obj.TIPO.Equals("LISTA"))
                {
                    DocumentoCartaBeneficiariosCargo documento = new DocumentoCartaBeneficiariosCargo();
                    stream = documento.crearListaBeneficiariosPdf(obj, obj.BENEFICIARIOS);
                }

                if (obj.TIPO.Equals("CARTA"))
                {
                    DocumentoCartaBeneficiariosLleno documento = new DocumentoCartaBeneficiariosLleno();
                    stream = documento.crearCartaBeneficiariosPdf(obj, obj.BENEFICIARIOS);
                }
                if (stream != null)
                    return File(stream.ToArray(), "application/pdf", "CartaBeneficiarios.pdf");
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
            }
            return null;
        }
    }
}