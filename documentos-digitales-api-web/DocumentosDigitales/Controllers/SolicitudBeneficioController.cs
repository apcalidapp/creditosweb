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
using System.Text;
using System.Threading.Tasks;
using System.Web.Mvc;


namespace DocumentosDigitales.Controllers
{
    [Authorization]
    public class SolicitudBeneficioController : Controller
    {
        readonly log4net.ILog log = log4net.LogManager.GetLogger(
            System.Reflection.MethodBase.GetCurrentMethod().DeclaringType
        );
        // GET: SolicitudBeneficio
        [HttpPost]
        public FileContentResult ObtenerArchivoSolicitud(SIO_SOLICITUD_BENEFICIO_CAB obj)
        {
            try
            {
                HttpClienteCustom httpcliente = new HttpClienteCustom();
                string json = httpcliente.HttpCliente(Constantes.URL_OBTENER_SOLICITUD_BENEFICIO, obj);
                List<SolicitudBeneficioEntity> list = JsonConvert.DeserializeObject<List<SolicitudBeneficioEntity>>(json);
                SolicitudBeneficioEntity entity = new SolicitudBeneficioEntity();
                if (list != null && list.Count > 0)
                {
                    entity = list[0];
                    if (entity.MENSAJE != null)
                    {
                        throw new Exception(entity.MENSAJE);
                    }
                    DocumentoSolicitudBeneficio documento = new DocumentoSolicitudBeneficio();
                    MemoryStream ms = documento.crearSolicitudBeneficioPdf(entity, false);
                    if (ms != null)
                        return File(ms.ToArray(), "application/pdf", "SolicitudBeneficio.pdf");
                }
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
            }
            return null;
        }
        [HttpPost]
        public string UploadSolicitud()
        {
            string json = "";
            try
            {
                string CODSOL = ObjectUtil.GetStringOrNull(Request.Params["CODSOL"]);
                string FIRMADOC = ObjectUtil.GetStringOrNull(Request.Params["FIRMADOC"]);
                string FLG_OBS = ObjectUtil.GetStringOrNull(Request.Params["FLG_OBS"]);

                var content = new MultipartFormDataContent();
                if (CODSOL != null)
                    content.Add(new StringContent(CODSOL), "CODSOL");
                if (FIRMADOC != null)
                    content.Add(new StringContent(FIRMADOC), "FIRMADOC");
                if (FLG_OBS != null)
                    content.Add(new StringContent(FLG_OBS), "FLG_OBS");

                using (HttpClient httpClient = new HttpClient())
                {
                    HttpResponseMessage responseMessage = httpClient.PostAsync(Constantes.URL_UPDATE_SOLICITUD_BENEFICIO_DOCUMENTO, content).Result;
                    responseMessage.EnsureSuccessStatusCode();
                    json = responseMessage.Content.ReadAsStringAsync().Result;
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
        public string ReconocimientoFacial(RequestSolicitudBeneficio obj)
        {
            ResponseReconocimiento respuesta = new ResponseReconocimiento();
            try
            {
                var content = new MultipartFormDataContent();
                string CODSOL = ObjectUtil.GetStringOrNull(obj.CODSOL);
                if (CODSOL != null)
                    content.Add(new StringContent(CODSOL), "CODSOL");
                content.Add(new StringContent("F"), "FIRMADOC");

                HttpClienteCustom httpCliente = new HttpClienteCustom();

                decimal total_intento = 0;

                CRE_TABLA_PARAMETRO request_parametro = new CRE_TABLA_PARAMETRO();
                request_parametro.OPCION = "2";
                request_parametro.CODTAB = "F";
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

                string json = httpCliente.HttpCliente(Constantes.URL_OBTENER_SOLICITUD_BENEFICIO, obj);
                List<SolicitudBeneficioEntity> list = JsonConvert.DeserializeObject<List<SolicitudBeneficioEntity>>(json);
                SolicitudBeneficioEntity entity = null;
                if (list != null && list.Count > 0)
                {
                    entity = list[0];
                    if (entity.MENSAJE != null)
                    {
                        throw new Exception(entity.MENSAJE);
                    }
                }
                if (entity == null)
                {
                    throw new Exception("PROBLEMAS AL OBTENER LA SOLICITUD DE BENEFICIO");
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

                    entity.FOTO = bytes_foto;

                    DocumentoSolicitudBeneficio documento = new DocumentoSolicitudBeneficio();
                    MemoryStream ms = documento.crearSolicitudBeneficioPdf(entity, true);

                    SIO_SOLICITUD_BENEFICIO_ADJ newArchivo = new SIO_SOLICITUD_BENEFICIO_ADJ();
                    SIO_SOLICITUD_BENEFICIO_ADJ adjuntoGlobal = new SIO_SOLICITUD_BENEFICIO_ADJ();
                    if (entity.TIPSOL.Equals("R"))
                    {
                        newArchivo.CODDOC = "06";
                        adjuntoGlobal.CODDOC = "01";
                        adjuntoGlobal.NOMARC = "Documentos de Sol. Beneficio por Retiro.pdf";
                    }

                    if (entity.TIPSOL.Equals("I"))
                    {
                        newArchivo.CODDOC = "13";
                        adjuntoGlobal.CODDOC = "07";
                        adjuntoGlobal.NOMARC = "Documentos de Sol. Beneficio por Invalidez.pdf";
                    }

                    newArchivo.NOMARC = "Solicitud de beneficio.pdf";
                    newArchivo.FILEBYTES = ms.ToArray();
                    newArchivo.ESTARC = 1;

                    string result = httpCliente.HttpCliente(Constantes.URL_LISTAR_ARCHIVOS_SOLICITUD_BENEFICIO, obj);
                    List<SIO_SOLICITUD_BENEFICIO_ADJ> archivoPDFs = JsonConvert.DeserializeObject<List<SIO_SOLICITUD_BENEFICIO_ADJ>>(result);
                    List<SIO_SOLICITUD_BENEFICIO_ADJ> archivoPDFsNew = new List<SIO_SOLICITUD_BENEFICIO_ADJ>();
                    if (archivoPDFs != null && archivoPDFs.Count > 0)
                    {
                        if (archivoPDFs[0].MENSAJE != null)
                        {
                            throw new Exception(archivoPDFs[0].MENSAJE);
                        }
                        foreach (SIO_SOLICITUD_BENEFICIO_ADJ adjunto_archivo in archivoPDFs)
                        {
                            MemoryStreamCustom memory = httpCliente.HttpClienteMemoryStreamCustom(Constantes.URL_OBTENER_FILE_SOLICITUD_BENEFICIO, adjunto_archivo);
                            if (memory.memoryStream != null && memory.memoryStream.ToArray().Length > 0)
                                adjunto_archivo.FILEBYTES = memory.memoryStream.ToArray();
                        }


                        for (var i = 0; i < archivoPDFs.Count; i++)
                        {
                            Boolean archivoPersistente = true;
                            // removiendo el archivo global
                            if (archivoPDFs[i].CODDOC.Equals("01") || archivoPDFs[i].CODDOC.Equals("07"))
                            {
                                adjuntoGlobal = archivoPDFs[i];
                                //archivoPDFs.RemoveAt(i);
                                archivoPersistente = false;
                            }
                            //removiendo la antigua solicitud
                            if (archivoPDFs[i].CODDOC.Equals("06") || archivoPDFs[i].CODDOC.Equals("13"))
                            {
                                //archivoPDFs.RemoveAt(i);
                                archivoPersistente = false;
                            }
                            if (archivoPersistente)
                            {
                                archivoPDFsNew.Add(archivoPDFs[i]);
                            }

                        }
                    }
                    archivoPDFsNew.Add(newArchivo);
                    archivoPDFsNew = archivoPDFsNew.OrderBy(o => o.orden).ToList();
                    Document document = null;
                    PdfCopy writer = null;
                    MemoryStream memStream = new MemoryStream();
                    foreach (SIO_SOLICITUD_BENEFICIO_ADJ pdf in archivoPDFsNew)
                    {
                        byte[] pdfByteArray = pdf.FILEBYTES;
                        PdfReader reader = new PdfReader(pdfByteArray);
                        int numberOfPages = reader.NumberOfPages;
                        if (document == null)
                        {
                            document = new Document(PageSize.A4);
                            writer = new PdfCopy(document, memStream);
                            document.Open();
                        }
                        PdfImportedPage page;
                        for (int i = 0; i < numberOfPages;)
                        {
                            ++i;
                            page = writer.GetImportedPage(reader, i);
                            writer.AddPage(page);
                        }
                    }
                    if (document != null)
                        document.Close();

                    adjuntoGlobal.FILEBYTES = memStream.ToArray();
                    archivoPDFsNew.Add(adjuntoGlobal);
                    foreach (SIO_SOLICITUD_BENEFICIO_ADJ file in archivoPDFsNew)
                    {
                        HttpContent fileContent = new ByteArrayContent(file.FILEBYTES);
                        fileContent.Headers.Add("Content-Type", "application/pdf");
                        fileContent.Headers.Add("Content-Disposition", String.Format("attachment;name={0}; filename=\"{1}\"", file.CODDOC, new string(Encoding.UTF8.GetBytes(file.NOMARC).Select(y => (char)y).ToArray())));
                        content.Add(fileContent);
                    }
                    content.Add(new StringContent("" + fac.CODBIOFACIAL), "CODBIOFACIAL");
                    content.Add(new StringContent("" + fac.TOKEN), "TOKEN");
                    content.Add(new StringContent("" + obj.AUTDATOS), "AUTDATOS");
                    using (HttpClient httpClient = new HttpClient())
                    {
                        HttpResponseMessage responseMessage = httpClient.PostAsync(Constantes.URL_UPLOAD_FACIAL_SOLICITUD_BENEFICIO, content).Result;
                        responseMessage.EnsureSuccessStatusCode();
                        json = responseMessage.Content.ReadAsStringAsync().Result;
                    }
                    return json;
                }
                else
                {
                    string json_guardar = grabarintento(obj);
                    int intentos = 0;
                    ResponseIntento obj_intento = JsonConvert.DeserializeObject<ResponseIntento>(json_guardar);

                   if (obj_intento != null && obj_intento.NROINTENTO > 0)
                    {
                      intentos = Convert.ToInt16(total_intento - obj_intento.NROINTENTO);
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

        private string grabarintento(RequestSolicitudBeneficio obj)
        {
            HttpClienteCustom httpcliente = new HttpClienteCustom();
            return httpcliente.HttpCliente(Constantes.URL_GUARDAR_INTENTO_SOLICITUD_BENEFICIO, obj);
        }

        [HttpGet]
        public void verArchivoDocuBeneficios(BeneficioRequest obj)
        {
            try
            {
                HttpClienteCustom httpCliente = new HttpClienteCustom();
                MemoryStream memoryStreamBeneficios = httpCliente.HttpClienteMemoryStream(Constantes.URL_OBTENER_ARCHIVO_DOCU_BENEFICIOS, obj);
                MemoryStream memoryStreamTramites = httpCliente.HttpClienteMemoryStream(Constantes.URL_OBTENER_ARCHIVO_DOCU_TRAMITES, obj);

                //unir archivos
                List<byte[]> lbarray = new List<byte[]>();
                Document document = null;
                PdfCopy writer = null;
                MemoryStream memStream = new MemoryStream();

                if (memoryStreamBeneficios != null && memoryStreamBeneficios.ToArray().Length > 0)
                    lbarray.Add(memoryStreamBeneficios.ToArray());
                if (memoryStreamTramites != null && memoryStreamTramites.ToArray().Length > 0)
                    lbarray.Add(memoryStreamTramites.ToArray());

                if (lbarray != null && lbarray.Count > 0)
                {
                    foreach (byte[] pdf in lbarray)
                    {
                        byte[] pdfByteArray = pdf.ToArray();
                        PdfReader reader = new PdfReader(pdfByteArray);
                        int numberOfPages = reader.NumberOfPages;
                        if (document == null)
                        {
                            document = new Document(PageSize.A4);
                            writer = new PdfCopy(document, memStream);
                            document.Open();
                        }
                        PdfImportedPage page;
                        for (int i = 0; i < numberOfPages;)
                        {
                            ++i;
                            page = writer.GetImportedPage(reader, i);
                            writer.AddPage(page);
                        }
                    }
                }
                if (document != null)
                    document.Close();

                Response.Clear();
                Response.ContentType = "application/pdf";
                Response.AddHeader("Content-Disposition", string.Format("inline;filename={0}", "archivo.pdf"));
                Response.BinaryWrite(memStream.ToArray());
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                Response.Clear();
                Response.Write(ExceptionUtil.ExceptionJson(ex));
            }
        }
        /// <summary>
        /// ADJUNTAR DOCUMENTOS DESDE EL SISTEMA DE PREVISION
        /// </summary>
        /// <returns></returns>
        //[HttpPost]
        //public string grabarDocumentosTramite2()
        //{
        //    string json = "";
        //    try
        //    {
        //        string CODSOL = ObjectUtil.GetStringOrNull(Request.Params["CODSOL"]);                                
        //        string TIPODOC = "T";

        //        var content = new MultipartFormDataContent();
        //        if (CODSOL != null)
        //            content.Add(new StringContent(CODSOL), "CODSOL");                
        //        if (TIPODOC != null)
        //            content.Add(new StringContent(TIPODOC), "TIPODOC");

        //        SIO_SOLICITUD_BENEFICIO_ADJ newArchivo = new SIO_SOLICITUD_BENEFICIO_ADJ();
        //        List<ArchivoPDF> docs = new List<ArchivoPDF>();
        //        var request = System.Web.HttpContext.Current.Request;
        //        if (request.Files.Count > 0)
        //        {
        //            int j = 0;
        //            foreach (string file in request.Files)
        //            {
        //                var postedFile = request.Files[j];
        //                if (!postedFile.FileName.Trim().Equals(""))
        //                {
        //                    byte[] Bytes = new byte[postedFile.InputStream.Length + 1];
        //                    postedFile.InputStream.Read(Bytes, 0, Bytes.Length);

        //                    if (postedFile.ContentType.ToLower().Equals("application/pdf"))
        //                    {
        //                        string namefile = postedFile.FileName;
        //                        ArchivoPDF archivo = new ArchivoPDF();
        //                        archivo.Bytes = Bytes;
        //                        archivo.file = file;
        //                        archivo.name = namefile;
        //                        docs.Add(archivo);
        //                    }
        //                    else
        //                    {
        //                        iTextSharp.text.Rectangle pageSize = null;
        //                        using (Bitmap srcImage = new Bitmap(postedFile.InputStream))
        //                        {
        //                            pageSize = new iTextSharp.text.Rectangle(0, 0, srcImage.Width, srcImage.Height);
        //                        }
        //                        using (var ms = new MemoryStream())
        //                        {
        //                            var documento = new iTextSharp.text.Document(pageSize, 0, 0, 0, 0);
        //                            iTextSharp.text.pdf.PdfWriter.GetInstance(documento, ms).SetFullCompression();
        //                            documento.Open();
        //                            var image = iTextSharp.text.Image.GetInstance(Bytes);
        //                            documento.Add(image);
        //                            documento.Close();
        //                            string namefile = postedFile.FileName;
        //                            string name = namefile.Substring(0, namefile.LastIndexOf(".", StringComparison.Ordinal) - 1) + ".pdf";
        //                            ArchivoPDF archivo = new ArchivoPDF();
        //                            archivo.Bytes = ms.ToArray();
        //                            archivo.file = file;
        //                            archivo.name = name;
        //                            docs.Add(archivo);
        //                        }
        //                    }
        //                }
        //                j = j + 1;
        //            }
        //        }
        //        if (docs.Count > 0)
        //        {
        //            List<GrupoArchivoPDF> groupArchivo = new List<GrupoArchivoPDF>();
        //            foreach (ArchivoPDF pdf in docs)
        //            {
        //                bool existe = false;
        //                foreach (GrupoArchivoPDF grupo in groupArchivo)
        //                {
        //                    if (grupo.file.Equals(pdf.file))
        //                    {
        //                        existe = true;
        //                        break;
        //                    }
        //                }
        //                if (!existe)
        //                {
        //                    GrupoArchivoPDF grAr = new GrupoArchivoPDF();
        //                    grAr.file = pdf.file;
        //                    groupArchivo.Add(grAr);
        //                }
        //                foreach (GrupoArchivoPDF grupo in groupArchivo)
        //                {
        //                    if (grupo.file.Equals(pdf.file))
        //                    {
        //                        grupo.archivoPDFs.Add(pdf);
        //                    }
        //                }
        //            }

        //            GrupoArchivoPDF grupoArchivoTodo = new GrupoArchivoPDF();
        //            if (TIPODOC.Equals("T"))
        //            {
        //                grupoArchivoTodo.file = "20";
        //            }                    

        //            List<ArchivoPDF> unirArchivos = new List<ArchivoPDF>();
        //            foreach (GrupoArchivoPDF grupo in groupArchivo)
        //            {
        //                foreach (ArchivoPDF archivoPDF in grupo.archivoPDFs)
        //                {
        //                    unirArchivos.Add(archivoPDF);
        //                }
        //            }

        //            //Obtener Archivos almacenados de tipo tramite
        //            string valor = null;
        //            SIO_SOLICITUD_BENEFICIO_CAB objcab = new SIO_SOLICITUD_BENEFICIO_CAB();
        //            HttpClienteCustom httpCliente = new HttpClienteCustom();
        //            objcab.CODSOL = int.Parse(CODSOL);
        //            string json_tipos_docs = httpCliente.HttpCliente(Constantes.LISTA_TIPO_DOCUMENTOS_TRAMITE, objcab);
        //            List<SIO_SOLICITUD_BENEFICIO_ADJ> lisTiposDocs = JsonConvert.DeserializeObject<List<SIO_SOLICITUD_BENEFICIO_ADJ>>(json_tipos_docs);

        //            foreach (SIO_SOLICITUD_BENEFICIO_ADJ tipo in lisTiposDocs)
        //            {
        //                if (tipo.CODDOC.Equals("20"))
        //                {
        //                    //no debe unir estE archivos ya que son para almacenar el total
        //                }
        //                else
        //                {
        //                    valor = null;
        //                    foreach (ArchivoPDF archi in unirArchivos)
        //                    {
        //                        if (tipo.CODDOC.Equals(archi.file))
        //                        {
        //                            valor = "S";
        //                            break;
        //                        }
        //                        else
        //                        {
        //                            valor = "N";
        //                        }
        //                    }

        //                    if (valor != null & valor.Equals("N"))
        //                    {
        //                        objcab.CODDOC = tipo.CODDOC;
        //                        MemoryStream mem = httpCliente.HttpClienteMemoryStream(Constantes.URL_OBTENER_FILE_SOLICITUD_BENEFICIO, objcab);
        //                        ArchivoPDF objAr = new ArchivoPDF();
        //                        objAr.Bytes = mem.ToArray();
        //                        objAr.file = tipo.CODDOC;
        //                        unirArchivos.Add(objAr);
        //                    }
        //                }
        //            }

        //            unirArchivos = unirArchivos.OrderBy(o => o.file).ToList();
        //            grupoArchivoTodo.archivoPDFs = unirArchivos;
        //            groupArchivo.Add(grupoArchivoTodo);
        //            /***********************************
        //             * COMPLETAR NOMBRES DE LOS ARCHIVOS
        //             * ********************************/
        //            HttpClienteCustom httpcliente = new HttpClienteCustom();
        //            SIO_BEN_TIPO_DOCUMENTO tipo_documento = new SIO_BEN_TIPO_DOCUMENTO();
        //            tipo_documento.OPCION = 1;
        //            string json_apo201 = httpcliente.HttpCliente(Constantes.URL_TIPO_DOCUMENTO_SOLICITUD_BENEFICIO, tipo_documento);
        //            List<SIO_BEN_TIPO_DOCUMENTO> tipos = JsonConvert.DeserializeObject<List<SIO_BEN_TIPO_DOCUMENTO>>(json_apo201);
        //            if (tipos == null || tipos != null && tipos.Count == 0)
        //            {
        //                throw new Exception("EN LA SOLICITUD DE BENEFICIOS NO EXISTEN LOS TIPOS DE DOCUMENTOS");
        //            }
        //            if (tipos[0].MENSAJE != null)
        //            {
        //                throw new Exception(tipos[0].MENSAJE);
        //            }
        //            foreach (GrupoArchivoPDF g in groupArchivo)
        //            {
        //                foreach (SIO_BEN_TIPO_DOCUMENTO tipo in tipos)
        //                {
        //                    if (g.file.Equals(tipo.CODDOC))
        //                    {
        //                        g.name = tipo.NOMDOC + ".pdf";
        //                        break;
        //                    }
        //                }
        //            }

        //            groupArchivo = groupArchivo.OrderBy(o => o.file).ToList();
        //            foreach (GrupoArchivoPDF grupo in groupArchivo)
        //            {
        //                Document document = null;
        //                PdfCopy writer = null;
        //                MemoryStream memStream = new MemoryStream();
        //                foreach (ArchivoPDF pdf in grupo.archivoPDFs)
        //                {
        //                    byte[] pdfByteArray = pdf.Bytes;
        //                    PdfReader reader = new PdfReader(pdfByteArray);
        //                    int numberOfPages = reader.NumberOfPages;
        //                    if (document == null)
        //                    {
        //                        document = new Document(PageSize.A4);
        //                        writer = new PdfCopy(document, memStream);
        //                        document.Open();
        //                    }
        //                    PdfImportedPage page;
        //                    for (int i = 0; i < numberOfPages;)
        //                    {
        //                        ++i;
        //                        page = writer.GetImportedPage(reader, i);
        //                        writer.AddPage(page);
        //                    }
        //                }
        //                document.Close();
        //                grupo.memStream = memStream;
        //            }
        //            foreach (GrupoArchivoPDF grupo in groupArchivo)
        //            {
        //                HttpContent fileContent = new ByteArrayContent(grupo.memStream.ToArray());
        //                fileContent.Headers.Add("Content-Type", "application/pdf");
        //                fileContent.Headers.Add("Content-Disposition", String.Format("attachment;name={0}; filename=\"{1}\"", grupo.file, new string(Encoding.UTF8.GetBytes(grupo.name).Select(y => (char)y).ToArray())));
        //                content.Add(fileContent);
        //            }
        //        }

        //        using (HttpClient httpClient = new HttpClient())
        //        {
        //            HttpResponseMessage responseMessage = httpClient.PostAsync(Constantes.URL_GRABA_DOCUMENTOS_TRAMITE, content).Result;
        //            responseMessage.EnsureSuccessStatusCode();
        //            json = responseMessage.Content.ReadAsStringAsync().Result;
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        ExceptionUtil.GrabarError(ex);
        //        json = ExceptionUtil.ExceptionJson(ex);
        //    }
        //    return json;
        //}

        /// <summary>
        /// ADJUNTAR DOCUMENTOS DESDE EL SISTEMA DE PREVISION
        /// </summary>
        /// <returns></returns>
        public string grabarDocumentosTramite()
        {
            String json = "";
            try
            {
                string CODSOL = ObjectUtil.GetStringOrNull(Request.Params["CODSOL"]);
                string USUREG = ObjectUtil.GetStringOrNull(Request.Params["USUREG"]);
                string TIPODOC = "T";
                List<Archivo> documentos = new List<Archivo>();
                var request = System.Web.HttpContext.Current.Request;
                if (request.Files.Count > 0)
                {
                    int j = 0;
                    foreach (string file in request.Files)
                    {
                        var postedFile = request.Files[j];
                        if (!postedFile.FileName.Trim().Equals(""))
                        {
                            byte[] Bytes = new byte[postedFile.InputStream.Length + 1];
                            postedFile.InputStream.Read(Bytes, 0, Bytes.Length);
                            Archivo a = new Archivo();
                            a.file = file;
                            a.fileName = postedFile.FileName;
                            a.contentType = postedFile.ContentType;
                            a.bytes = Bytes;
                            documentos.Add(a);
                        }
                        j = j + 1;
                    }
                }
                json = ProcessUploadedFiles(CODSOL, USUREG, TIPODOC, documentos);
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                json = ExceptionUtil.ExceptionJson(ex);
            }
            return json;
        }

        private string ProcessUploadedFiles(string CODSOL, string USUREG, string TIPODOC, List<Archivo> files)
        {
            string json = "";
            try
            {
                var content = new MultipartFormDataContent();
                if (CODSOL != null)
                    content.Add(new StringContent(CODSOL), "CODSOL");
                if (TIPODOC != null)
                    content.Add(new StringContent(TIPODOC), "TIPODOC");
                if (USUREG != null)
                    content.Add(new StringContent(TIPODOC), "USUREG");

                SIO_SOLICITUD_BENEFICIO_ADJ newArchivo = new SIO_SOLICITUD_BENEFICIO_ADJ();
                List<ArchivoPDF> docs = new List<ArchivoPDF>();

                if (files != null && files.Count > 0)
                {
                    int j = 0;
                    foreach (Archivo archivo in files)
                    {
                        //var postedFile = request.Files[j];
                        if (!archivo.fileName.Trim().Equals(""))
                        {
                            /*byte[] Bytes = new byte[archivo.stream.Length + 1];
                            archivo.stream.Read(Bytes, 0, Bytes.Length);*/

                            if (archivo.contentType.ToLower().Equals("application/pdf"))
                            {
                                string namefile = archivo.fileName;
                                ArchivoPDF archivoPDF = new ArchivoPDF();
                                archivoPDF.Bytes = archivo.bytes;
                                archivoPDF.file = archivo.file;
                                archivoPDF.name = namefile;
                                archivoPDF.orden = archivo.orden;
                                docs.Add(archivoPDF);
                            }
                            else
                            {
                                iTextSharp.text.Rectangle pageSize = null;
                                MemoryStream msi = new MemoryStream(archivo.bytes);
                                using (Bitmap srcImage = new Bitmap(msi))
                                {
                                    pageSize = new iTextSharp.text.Rectangle(0, 0, srcImage.Width, srcImage.Height);
                                }
                                using (var ms = new MemoryStream())
                                {
                                    var documento = new iTextSharp.text.Document(pageSize, 0, 0, 0, 0);
                                    iTextSharp.text.pdf.PdfWriter.GetInstance(documento, ms).SetFullCompression();
                                    documento.Open();
                                    var image = iTextSharp.text.Image.GetInstance(archivo.bytes);
                                    documento.Add(image);
                                    documento.Close();
                                    string namefile = archivo.fileName;
                                    string name = namefile.Substring(0, namefile.LastIndexOf(".", StringComparison.Ordinal) - 1) + ".pdf";
                                    ArchivoPDF archivoPDF = new ArchivoPDF();
                                    archivoPDF.Bytes = ms.ToArray();
                                    archivoPDF.file = archivo.file;
                                    archivoPDF.name = name;
                                    archivoPDF.orden = archivo.orden;
                                    docs.Add(archivoPDF);
                                }
                            }
                        }
                        j = j + 1;
                    }
                }
                if (docs.Count > 0)
                {
                    List<GrupoArchivoPDF> groupArchivo = new List<GrupoArchivoPDF>();
                    foreach (ArchivoPDF pdf in docs)
                    {
                        bool existe = false;
                        foreach (GrupoArchivoPDF grupo in groupArchivo)
                        {
                            if (grupo.file.Equals(pdf.file))
                            {
                                existe = true;
                                break;
                            }
                        }
                        if (!existe)
                        {
                            GrupoArchivoPDF grAr = new GrupoArchivoPDF();
                            grAr.file = pdf.file;
                            grAr.orden = pdf.orden;
                            groupArchivo.Add(grAr);
                        }
                        foreach (GrupoArchivoPDF grupo in groupArchivo)
                        {
                            if (grupo.file.Equals(pdf.file))
                            {
                                grupo.archivoPDFs.Add(pdf);
                            }
                        }
                    }

                    GrupoArchivoPDF grupoArchivoTodo = new GrupoArchivoPDF();
                    if (TIPODOC.Equals("T"))
                    {
                        grupoArchivoTodo.file = "20";
                    }

                    List<ArchivoPDF> unirArchivos = new List<ArchivoPDF>();
                    foreach (GrupoArchivoPDF grupo in groupArchivo)
                    {
                        foreach (ArchivoPDF archivoPDF in grupo.archivoPDFs)
                        {

                            unirArchivos.Add(archivoPDF);
                        }
                    }

                    //Obtener Archivos almacenados de tipo tramite
                    string valor = null;
                    SIO_SOLICITUD_BENEFICIO_CAB objcab = new SIO_SOLICITUD_BENEFICIO_CAB();
                    HttpClienteCustom httpCliente = new HttpClienteCustom();
                    objcab.CODSOL = int.Parse(CODSOL);
                    string json_tipos_docs = httpCliente.HttpCliente(Constantes.LISTA_TIPO_DOCUMENTOS_TRAMITE, objcab);
                    List<SIO_SOLICITUD_BENEFICIO_ADJ> lisTiposDocs = JsonConvert.DeserializeObject<List<SIO_SOLICITUD_BENEFICIO_ADJ>>(json_tipos_docs);

                    foreach (SIO_SOLICITUD_BENEFICIO_ADJ tipo in lisTiposDocs)
                    {
                        if (tipo.CODDOC.Equals("20"))
                        {
                            //no debe unir estE archivos ya que son para almacenar el total
                        }
                        else
                        {
                            valor = null;
                            foreach (ArchivoPDF archi in unirArchivos)
                            {
                                if (tipo.CODDOC.Equals(archi.file))
                                {
                                    valor = "S";
                                    break;
                                }
                                else
                                {
                                    valor = "N";
                                }
                            }

                            if (valor != null & valor.Equals("N"))
                            {
                                objcab.CODDOC = tipo.CODDOC;
                                MemoryStream mem = httpCliente.HttpClienteMemoryStream(Constantes.URL_OBTENER_FILE_SOLICITUD_BENEFICIO, objcab);
                                ArchivoPDF objAr = new ArchivoPDF();
                                objAr.Bytes = mem.ToArray();
                                objAr.file = tipo.CODDOC;
                                objAr.orden = tipo.orden;
                                unirArchivos.Add(objAr);
                            }
                        }
                    }

                    unirArchivos = unirArchivos.OrderBy(o => o.orden).ToList();
                    grupoArchivoTodo.archivoPDFs = unirArchivos;
                    groupArchivo.Add(grupoArchivoTodo);
                    /***********************************
                     * COMPLETAR NOMBRES DE LOS ARCHIVOS
                     * ********************************/
                    HttpClienteCustom httpcliente = new HttpClienteCustom();
                    SIO_BEN_TIPO_DOCUMENTO tipo_documento = new SIO_BEN_TIPO_DOCUMENTO();
                    tipo_documento.OPCION = 1;
                    string json_apo201 = httpcliente.HttpCliente(Constantes.URL_TIPO_DOCUMENTO_SOLICITUD_BENEFICIO, tipo_documento);
                    List<SIO_BEN_TIPO_DOCUMENTO> tipos = JsonConvert.DeserializeObject<List<SIO_BEN_TIPO_DOCUMENTO>>(json_apo201);
                    if (tipos == null || tipos != null && tipos.Count == 0)
                    {
                        throw new Exception("EN LA SOLICITUD DE BENEFICIOS NO EXISTEN LOS TIPOS DE DOCUMENTOS");
                    }
                    if (tipos[0].MENSAJE != null)
                    {
                        throw new Exception(tipos[0].MENSAJE);
                    }
                    foreach (GrupoArchivoPDF g in groupArchivo)
                    {
                        foreach (SIO_BEN_TIPO_DOCUMENTO tipo in tipos)
                        {
                            if (g.file.Equals(tipo.CODDOC))
                            {
                                g.name = tipo.NOMDOC + ".pdf";
                                break;
                            }
                        }
                    }

                    groupArchivo = groupArchivo.OrderBy(o => o.file).ToList();
                    foreach (GrupoArchivoPDF grupo in groupArchivo)
                    {
                        Document document = null;
                        PdfCopy writer = null;
                        MemoryStream memStream = new MemoryStream();
                        foreach (ArchivoPDF pdf in grupo.archivoPDFs)
                        {
                            byte[] pdfByteArray = pdf.Bytes;
                            PdfReader reader = new PdfReader(pdfByteArray);
                            int numberOfPages = reader.NumberOfPages;
                            if (document == null)
                            {
                                document = new Document(PageSize.A4);
                                writer = new PdfCopy(document, memStream);
                                document.Open();
                            }
                            PdfImportedPage page;
                            for (int i = 0; i < numberOfPages;)
                            {
                                ++i;
                                page = writer.GetImportedPage(reader, i);
                                writer.AddPage(page);
                            }
                        }
                        document.Close();
                        grupo.memStream = memStream;
                    }
                    foreach (GrupoArchivoPDF grupo in groupArchivo)
                    {
                        HttpContent fileContent = new ByteArrayContent(grupo.memStream.ToArray());
                        fileContent.Headers.Add("Content-Type", "application/pdf");
                        fileContent.Headers.Add("Content-Disposition", String.Format("attachment;name={0}; filename=\"{1}\"", grupo.file, new string(Encoding.UTF8.GetBytes(grupo.name).Select(y => (char)y).ToArray())));
                        content.Add(fileContent);
                    }
                }

                using (HttpClient httpClient = new HttpClient())
                {
                    HttpResponseMessage responseMessage = httpClient.PostAsync(Constantes.URL_GRABA_DOCUMENTOS_TRAMITE, content).Result;
                    responseMessage.EnsureSuccessStatusCode();
                    json = responseMessage.Content.ReadAsStringAsync().Result;
                }
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                json = ExceptionUtil.ExceptionJson(ex);
            }
            return json;

        }

        /// <summary>
        /// Imprimir cargo de solicitud de beneficio
        /// </summary>
        [HttpPost]
        public FileContentResult imprimircargosolicituben(RequestSolBenImp obj)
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
                List<SolicitudBeneficioEntity> list = httpcliente.HttpCliente<List<SolicitudBeneficioEntity>>(Constantes.URL_OBTENER_SOLICITUD_BENEFICIO, obj, Authorization, Origin);
                SolicitudBeneficioEntity entity = new SolicitudBeneficioEntity();
                if (list != null && list.Count > 0)
                {
                    entity = list[0];
                    if (entity.MENSAJE != null)
                    {
                        throw new Exception(entity.MENSAJE);
                    }
                    entity.USUARIOIMP = obj.USUIMP;
                    DocumentoCargoSolicitudBeneficio documento = new DocumentoCargoSolicitudBeneficio();
                    MemoryStream memoryStream = documento.crearDocumento(entity);
                    if (memoryStream != null)
                        return File(memoryStream.ToArray(), "application/pdf", "CargoSolicitudBeneficio.pdf");
                }
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
            }
            return null;
        }

        [HttpPost]
        public FileContentResult imprimirCalificacionSolicBene(RequestSolBenImp obj)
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

                List<SolicitudBeneEntity> list1 = httpcliente.HttpCliente<List<SolicitudBeneEntity>>(Constantes.URL_OBTENER_SOLICITUD_BENE, obj, Authorization, Origin);
                SolicitudBeneEntity entity1 = new SolicitudBeneEntity();
                entity1 = list1[0];

                if (list1 != null)
                {
                    obj.CODSOL = entity1.CODSOL;
                    obj.ASODNI = entity1.ASODNI;

                    List<CalificacionBeneEntity> list2 = httpcliente.HttpCliente<List<CalificacionBeneEntity>>(Constantes.URL_OBTENER_CALIFICACON_SOL_BENE, obj, Authorization, Origin);
                    CalificacionBeneEntity entity2 = new CalificacionBeneEntity();
                    entity2 = list2[0];

                    List<IndicadoresBeneEntity> list3 = httpcliente.HttpCliente<List<IndicadoresBeneEntity>>(Constantes.URL_OBTENER_INDICADORES_CALIFICACION, obj, Authorization, Origin);
                    IndicadoresBeneEntity entity3 = new IndicadoresBeneEntity();
                    entity3 = list3[0];

                    if (entity1.MENSAJE != null)
                    {
                        throw new Exception(entity1.MENSAJE + " ");
                    }
                    if (entity2.MENSAJE != null)
                    {
                        throw new Exception(entity2.MENSAJE + " ");
                    }
                    if (entity3.MENSAJE != null)
                    {
                        throw new Exception(entity3.MENSAJE + " ");
                    }
                    //entity.USUARIOIMP = obj.USUIMP;
                    MemoryStream memoryStream = new MemoryStream();
                    switch (entity1.TIPSOL)
                    {
                        case "R":
                            DocumentoCalificacionRetiro dRetiro = new DocumentoCalificacionRetiro();
                            memoryStream = dRetiro.CrearDocumentoCalificacionRetiro(entity1, entity2, entity3);
                            break;
                        case "I":
                            DocumentoCalificacionInvalidez dInvalidez = new DocumentoCalificacionInvalidez();
                            memoryStream = dInvalidez.CrearDocumentoCalificacionInvalidez(entity1, entity2, entity3);
                            break;

                    }
                    if (memoryStream != null)
                        return File(memoryStream.ToArray(), "application/pdf", "HojaCalificacionSolicitudBeneficio.pdf");
                }
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
            }
            return null;
        }

        /// <summary>
        /// GENERAR DOCUMENTOS DESDE EL SISTEMA DE PREVISION
        /// ANTES DE LA LIQUIDACIÓN
        /// </summary>
        /// <returns></returns>
        [HttpPost]
        public string grabarDocumentos(RequestReportePrevision obj)
        {
            HttpClienteCustom httpcliente = null;
            APO201 apo201 = null;
            string json = "";
            try
            {

                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });

                httpcliente = new HttpClienteCustom();
                RequestTipoDocumento tipoDocumento = new RequestTipoDocumento() { TIPO = "T" };
                List<ResponseTipoDocumentoPre> tipoDocumentos = httpcliente
                    .HttpCliente<List<ResponseTipoDocumentoPre>>(Constantes.URL_REP_TIPOS_DOCUMENTOS_PREVISION, tipoDocumento, null, null);

                List<Archivo> archivos = new List<Archivo>();
                foreach (ResponseTipoDocumentoPre tip in tipoDocumentos)
                {
                    Archivo a = new Archivo();
                    a.contentType = "application/pdf";
                    a.file = tip.CODDOC;
                    if (tip.CODDOC.Equals("14") && obj.ASOID != null)
                    { //Consulta Reniec                  
                        string json_apo201 = httpcliente.HttpCliente(Constantes.URL_OBTENER_ASOCIADO, obj);
                        List<APO201> apos = JsonConvert.DeserializeObject<List<APO201>>(json_apo201);

                        if (apos != null && apos.Count > 0)
                        {
                            apo201 = apos[0];
                        }
                        else
                        {
                            throw new Exception("Docente no encontrado");
                        }

                        //Consulta Reniec
                        DatosPersonaDniGetRequest objCR = new DatosPersonaDniGetRequest();
                        objCR.ASODNI = apo201.ASODNI;
                        objCR.IRRENIEC = false;
                        objCR.CODAPLI = Constantes.CODAPLI;
                        objCR.CODARECARCONS = 22;
                        objCR.OPCION = 1;
                        objCR.CODOPCION = "000516";
                        objCR.PROCESO = 1;
                        objCR.USUREG = obj.USUARIO;

                        json = httpcliente.HttpCliente(Constantes.URL_BUSCAR_RENIEC, objCR, null, null);
                        ParamReniec param = JsonConvert.DeserializeObject<ParamReniec>(json);
                        DocumentoReniecPDF documento = new DocumentoReniecPDF();
                        MemoryStream ms = documento.crearConsultaReniecPdf(param);
                        a.bytes = ms.ToArray();
                        a.fileName = "Consulta Reniec.pdf";
                        ms.Dispose();
                        archivos.Add(a);
                    }

                    if (tip.CODDOC.Equals("18") && obj.ASOID != null)
                    {
                        // Reporte Cuenta Individual
                        RequestCuenta objCI = new RequestCuenta();
                        objCI.asoid = obj.ASOID;
                        HttpClienteCustom httpCliente = new HttpClienteCustom();

                        CuentaIndividualData data = httpcliente.HttpCliente<CuentaIndividualData>(Constantes.URL_REP_RESUMEN_CTAIND, obj, null, null);
                        MemoryStream memoryStream = null;
                        if (data != null && data.RESULTADO.Count > 0 && data.RESULTADO[0].SUCCESS != 0)
                        {
                            DocumentoResumenCtaInd reporte = new DocumentoResumenCtaInd();
                            memoryStream = reporte.crear(data);

                            a.bytes = memoryStream.ToArray();
                            a.fileName = "Cuenta Individual.pdf";
                            memoryStream.Dispose();
                            archivos.Add(a);
                        }
                    }
                    if (tip.CODDOC.Equals("17") && obj.ASOID != null)
                    {
                        List<ResumenReporteFsc> responseResumenFSC = httpcliente.HttpCliente<List<ResumenReporteFsc>>(Constantes.URL_REP_RESUMEN_FSC, obj, null, null);
                        if (responseResumenFSC != null && responseResumenFSC.Count > 0)
                        {
                            DocumentoPreResumenFSC reporte = new DocumentoPreResumenFSC();
                            MemoryStream mstream = reporte.crear(responseResumenFSC);
                            a.bytes = mstream.ToArray();
                            a.fileName = "Resumen fondo solidario.pdf";
                            mstream.Dispose();
                            archivos.Add(a);
                        }
                    }

                    if (tip.CODDOC.Equals("25") && obj.PVSEXPNRO != null) //aceptacion
                    {
                        AceptacionExpediente data4 = httpcliente.HttpCliente<AceptacionExpediente>(Constantes.URL_REP_ACEPTACION_EXP, obj, null, null);
                        if (data4 != null && data4.DETALLE.Count > 0)
                        {
                            DocumentoAceptacionExpediente Documento = new DocumentoAceptacionExpediente();
                            MemoryStream mstream = Documento.CrearDocumentoAceptacionExpediente(data4.DETALLE);
                            a.bytes = mstream.ToArray();
                            a.fileName = "Aceptación del expediente.pdf";
                            mstream.Dispose();
                            archivos.Add(a);
                        }
                    }

                    if (tip.CODDOC.Equals("15") && obj.ASOID != null)//cronograma antes
                    {
                        obj.TIPO = "1";
                        List<LidCronoCredCab> data5 = httpcliente.HttpCliente<List<LidCronoCredCab>>(Constantes.URL_REP_CRONOGRAMA_PAGOS, obj, null, null);
                        if (data5 != null && data5.Count > 0)
                        {
                            List<Archivo> archivos_creditos = new List<Archivo>();
                            CronogramaLiquidacion data6 = null;
                            foreach (LidCronoCredCab cre in data5)
                            {
                                data6 = httpcliente
                                        .HttpCliente<CronogramaLiquidacion>(Constantes.URL_REP_CRONOGRAMA_DETALLE, cre, null, null);

                                DocumentoLiqCronogramaCredito reporte = new DocumentoLiqCronogramaCredito();
                                MemoryStream mstream = reporte.DocLiqCronogramaPagos(cre, data6.DETALLE, data6.RESULTOTAL[0]);

                                Archivo archivo = new Archivo();
                                archivo.bytes = mstream.ToArray();
                                mstream.Dispose();
                                archivos_creditos.Add(archivo);
                            }
                            if (archivos_creditos.Count > 0)
                            {
                                MemoryStream memStream = new MemoryStream();
                                Document document = new Document(PageSize.A4);
                                PdfCopy writer = new PdfCopy(document, memStream);
                                document.Open();

                                foreach (Archivo pdf in archivos_creditos)
                                {
                                    byte[] pdfByteArray = pdf.bytes;
                                    PdfReader reader = new PdfReader(pdfByteArray);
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

                                a.bytes = memStream.ToArray();
                                a.fileName = "Cronograma de créditos Antes liquidación.pdf";
                                archivos.Add(a);
                            }
                        }
                        else
                        {
                            List<LidCronoCredCab> data7 = httpcliente.HttpCliente<List<LidCronoCredCab>>(Constantes.URL_OBTENER_ASOCIADO, obj, null, null);
                            if (data7 != null && data7.Count > 0)
                            {
                                DocumentoLiqEstadoCuenta reporte = new DocumentoLiqEstadoCuenta();
                                MemoryStream mstream = reporte.DocLiqEstadoCuenta(data7[0]);
                                a.bytes = mstream.ToArray();
                                a.fileName = "Estado de cuenta de créditos sin credito vigente.pdf";
                                mstream.Dispose();
                                archivos.Add(a);
                            }

                        }
                    }

                    if (tip.CODDOC.Equals("26") && obj.ASOID != null && obj.PVSEXPNRO != null)//validacion
                    {
                        List<LiqValidacion> data7 = httpcliente.HttpCliente<List<LiqValidacion>>(Constantes.URL_REP_VALIDACION_EXP, obj, null, null);
                        if (data7 != null && data7.Count > 0)
                        {
                            DocumentoLiqValidacion reporte = new DocumentoLiqValidacion();
                            MemoryStream mstream = reporte.DocLiqValidacion(data7[0]);
                            a.bytes = mstream.ToArray();
                            a.fileName = "Validación de la liquidación.pdf";
                            mstream.Dispose();
                            archivos.Add(a);
                        }
                    }
                }
                json = ProcessUploadedFiles(obj.CODSOL, obj.USUARIO, "T", archivos);
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                return ExceptionUtil.ExceptionJson(ex);
            }
            return json;
        }
        /// <summary>
        /// GENERAR DOCUMENTOS DESDE EL SISTEMA DE PREVISION
        /// DESPUÉS DE LA LIQUIDACIÓN
        /// </summary>
        /// <returns></returns>
        [HttpPost]
        public string grabarDocumentosPostLiquidacion(RequestReportePrevision obj)
        {
            HttpClienteCustom httpcliente = null;
            string json = "";
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });

                httpcliente = new HttpClienteCustom();
                RequestTipoDocumento tipoDocumento = new RequestTipoDocumento() { TIPO = "T" };
                List<ResponseTipoDocumentoPre> tipoDocumentos = httpcliente
                    .HttpCliente<List<ResponseTipoDocumentoPre>>(Constantes.URL_REP_TIPOS_DOCUMENTOS_PREVISION, tipoDocumento, null, null);

                List<Archivo> archivos = new List<Archivo>();
                foreach (ResponseTipoDocumentoPre tip in tipoDocumentos)
                {
                    Archivo a = new Archivo();
                    a.contentType = "application/pdf";
                    a.file = tip.CODDOC;
                    a.orden = tip.ORDEN;
                    //Cargos y Abonos
                    if (tip.CODDOC.Equals("21") && obj.ASOID != null && obj.PVSLBENNR != null)
                    {
                        ResponsePrevision data3 = httpcliente.HttpCliente<ResponsePrevision>(Constantes.URL_REP_CARGOS_ABONOS, obj, null, null);
                        if (data3 != null && (data3.CREDITOS.Count > 0 || data3.FONSOL.Count > 0 || data3.NIVAPO.Count > 0 || data3.DEVAPO.Count > 0 || data3.CCI.Count > 0))
                        {
                            DocumentoCargosYAbonos CargosABono = new DocumentoCargosYAbonos();
                            MemoryStream mstream = CargosABono.crearReporteCargosYAbonos(data3.CABECERA[0], data3.CREDITOS, data3.FONSOL, data3.NIVAPO, data3.DEVAPO, data3.CCI);
                            a.bytes = mstream.ToArray();
                            a.fileName = "Cargos y abonos en la liquidación.pdf";
                            mstream.Dispose();
                            archivos.Add(a);
                        }
                    }
                    //Cronograma Después
                    if (tip.CODDOC.Equals("16") && obj.ASOID != null && obj.PVSLBENNR != null)
                    {
                        obj.TIPO = "2";
                        List<LidCronoCredCab> data5 = httpcliente.HttpCliente<List<LidCronoCredCab>>(Constantes.URL_REP_CRONOGRAMA_PAGOS, obj, null, null);
                        if (data5 != null && data5.Count > 0)
                        {
                            List<Archivo> archivos_creditos = new List<Archivo>();
                            CronogramaLiquidacion data6 = null;
                            foreach (LidCronoCredCab cre in data5)
                            {
                                data6 = httpcliente
                                        .HttpCliente<CronogramaLiquidacion>(Constantes.URL_REP_CRONOGRAMA_DETALLE, cre, null, null);

                                DocumentoLiqCronogramaCredito reporte = new DocumentoLiqCronogramaCredito();
                                MemoryStream mstream = reporte.DocLiqCronogramaPagos(cre, data6.DETALLE, data6.RESULTOTAL[0]);
                                Archivo archivo = new Archivo();
                                archivo.bytes = mstream.ToArray();
                                mstream.Dispose();
                                archivos_creditos.Add(archivo);
                            }
                            if (archivos_creditos.Count > 0)
                            {
                                MemoryStream memStream = new MemoryStream();
                                Document document = new Document(PageSize.A4);
                                PdfCopy writer = new PdfCopy(document, memStream);
                                document.Open();

                                foreach (Archivo pdf in archivos_creditos)
                                {
                                    byte[] pdfByteArray = pdf.bytes;
                                    PdfReader reader = new PdfReader(pdfByteArray);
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

                                a.bytes = memStream.ToArray();
                                a.fileName = "Cronograma de créditos Despues de liquidación.pdf";
                                archivos.Add(a);
                            }
                        }
                    }

                    //Hoja de liquidación de Beneficio
                    if (tip.CODDOC.Equals("27") && obj.PVSLBENNR != null && obj.USUARIO != null)
                    {
                        LiquidacionBeneficio objLiquidacion = httpcliente
                        .HttpCliente<LiquidacionBeneficio>(Constantes.URL_REP_LIQUI_BENEFI_PREVISION, obj, null, null);
                        if (objLiquidacion != null)
                        {
                            DocumentoLiquidacionBeneficio reporte = new DocumentoLiquidacionBeneficio();
                            MemoryStream mstream = reporte.DocLiquidacionBeneficio(objLiquidacion.CABECERA[0],
                                                                           objLiquidacion.DETALLE_BENEFICIO,
                                                                           objLiquidacion.DETALLE_DEVOLUCIONES,
                                                                           objLiquidacion.DETALLE_DESCUENTOS,
                                                                           objLiquidacion.DETALLE_FORMA_PAGO,
                                                                           objLiquidacion.DETALLE_RET_JUDICIAL,
                                                                           objLiquidacion.DETALLE_OBSERVACIONES
                                                                           );
                            a.bytes = mstream.ToArray();
                            a.fileName = "Liquidación de beneficios.pdf";
                            mstream.Dispose();
                            archivos.Add(a);
                        }
                    }

                    if (tip.CODDOC.Equals("34") && obj.USUARIO != null)
                    {
                        DetalleReporteFsc data2 = httpcliente.HttpCliente<DetalleReporteFsc>(Constantes.URL_REP_DETALLE_FSC, obj, null, null);

                        if (data2 != null && data2.CABECERA != null && data2.CABECERA.Count > 0)
                        {
                            DocumentoPreDetalleFSC reporte = new DocumentoPreDetalleFSC();
                            MemoryStream mstream = reporte.crear(data2);
                            a.bytes = mstream.ToArray();
                            a.fileName = "Detalle fondo solidario despues de liquidación.pdf";
                            mstream.Dispose();
                            archivos.Add(a);
                        }
                    }
                    if (tip.CODDOC.Equals("26") && obj.ASOID != null && obj.PVSEXPNRO != null)//validacion
                    {
                        List<LiqValidacion> data7 = httpcliente.HttpCliente<List<LiqValidacion>>(Constantes.URL_REP_VALIDACION_EXP, obj, null, null);
                        if (data7 != null && data7.Count > 0)
                        {
                            DocumentoLiqValidacion reporte = new DocumentoLiqValidacion();
                            MemoryStream mstream = reporte.DocLiqValidacion(data7[0]);
                            a.bytes = mstream.ToArray();
                            a.fileName = "Validación de la liquidación.pdf";
                            mstream.Dispose();
                            archivos.Add(a);
                        }
                    }
                }
                json = ProcessUploadedFiles(obj.CODSOL, obj.USUARIO, "T", archivos);
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                return ExceptionUtil.ExceptionJson(ex);
            }
            return json;
        }


        [AllowAnonymous]
        [HttpGet]
        public void imprimirHojaLiquidacionBeneficio()
        {
            MemoryStream mstream = new MemoryStream();
            HttpClienteCustom httpcliente = null;
            try
            {

                RequestReportePrevision obj = new RequestReportePrevision();
                obj.PVSLBENNR = ObjectUtil.GetStringOrNull(Request.Params["PVSLBENNR"]);
                obj.USUARIO = ObjectUtil.GetStringOrNull(Request.Params["USUARIO"]);

                httpcliente = new HttpClienteCustom();

                if (obj.PVSLBENNR != null && obj.USUARIO != null)
                {
                    LiquidacionBeneficio objLiquidacion = httpcliente
                    .HttpCliente<LiquidacionBeneficio>(Constantes.URL_REP_LIQUI_BENEFI_PREVISION, obj, null, null);
                    if (objLiquidacion != null)
                    {
                        DocumentoLiquidacionBeneficio reporte = new DocumentoLiquidacionBeneficio();
                        mstream = reporte.DocLiquidacionBeneficio(objLiquidacion.CABECERA[0],
                                                                       objLiquidacion.DETALLE_BENEFICIO,
                                                                       objLiquidacion.DETALLE_DEVOLUCIONES,
                                                                       objLiquidacion.DETALLE_DESCUENTOS,
                                                                       objLiquidacion.DETALLE_FORMA_PAGO,
                                                                       objLiquidacion.DETALLE_RET_JUDICIAL,
                                                                       objLiquidacion.DETALLE_OBSERVACIONES
                                                                       );

                    }
                }

                Response.Clear();
                Response.ContentType = "application/pdf";
                Response.AddHeader("Content-Disposition", string.Format("inline;filename={0}", "DocumentacionCredito.pdf"));
                Response.BinaryWrite(mstream.ToArray());
                mstream.Dispose();


            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                Response.Clear();
                Response.Write(ExceptionUtil.ExceptionJson(ex));
            }
        }

        [AllowAnonymous]
        [HttpGet]
        public void imprimirResumenCtaInd()
        {
            MemoryStream mstream = null;
            HttpClienteCustom httpcliente = null;
            try
            {
                RequestReportePrevision obj = new RequestReportePrevision();
                obj.ASOID = ObjectUtil.GetStringOrNull(Request.Params["ASOID"]);
                obj.USUARIO = ObjectUtil.GetStringOrNull(Request.Params["USUARIO"]);
                httpcliente = new HttpClienteCustom();
                CuentaIndividualData data = httpcliente.HttpCliente<CuentaIndividualData>(Constantes.URL_REP_RESUMEN_CTAIND, obj, null, null);

                if (data != null && data.RESULTADO[0].SUCCESS != 0)
                {
                    DocumentoResumenCtaInd reporte = new DocumentoResumenCtaInd();
                    mstream = reporte.crear(data);

                    Response.Clear();
                    Response.ContentType = "application/pdf";
                    Response.AddHeader("Content-Disposition", string.Format("inline;filename={0}", "CuentaIndividualResumen.pdf"));
                    Response.BinaryWrite(mstream.ToArray());
                    mstream.Dispose();
                }
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                Response.Clear();
                Response.Write(ExceptionUtil.ExceptionJson(ex));
            }
        }


        [AllowAnonymous]
        [HttpGet]
        public void imprimirDocumentos()
        {
            List<MemoryStream> documentos = new List<MemoryStream>();
            MemoryStream mstream = null;
            string json = "";
            HttpClienteCustom httpcliente = null;
            APO201 apo201 = null;
            try
            {

                RequestReportePrevision obj = new RequestReportePrevision();
                obj.ASOID = ObjectUtil.GetStringOrNull(Request.Params["ASOID"]);
                obj.NUMDEU = ObjectUtil.GetStringOrNull(Request.Params["NUMDEU"]);
                obj.USUARIO = ObjectUtil.GetStringOrNull(Request.Params["USUARIO"]);
                obj.TIPO = ObjectUtil.GetStringOrNull(Request.Params["TIPO"]);
                obj.PVSLBENNR = ObjectUtil.GetStringOrNull(Request.Params["PVSLBENNR"]);
                obj.PVSEXPNRO = ObjectUtil.GetStringOrNull(Request.Params["PVSEXPNRO"]);

                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });

                httpcliente = new HttpClienteCustom();

                //Obteniendo datos del docente

                string json_apo201 = httpcliente.HttpCliente(Constantes.URL_OBTENER_ASOCIADO, obj);
                List<APO201> apos = JsonConvert.DeserializeObject<List<APO201>>(json_apo201);

                if (apos != null && apos.Count > 0)
                {
                    apo201 = apos[0];
                }
                else
                {
                    throw new Exception("Docente no encontrado");
                }

                //Consulta Reniec
                DatosPersonaDniGetRequest objCR = new DatosPersonaDniGetRequest();
                objCR.ASODNI = apo201.ASODNI;
                objCR.IRRENIEC = false;
                objCR.CODAPLI = Constantes.CODAPLI;
                objCR.CODARECARCONS = 22;
                objCR.OPCION = 1;
                objCR.CODOPCION = "000516";
                objCR.PROCESO = 1;
                objCR.USUREG = obj.USUARIO;


                json = httpcliente.HttpCliente(Constantes.URL_BUSCAR_RENIEC, objCR, null, null);
                ParamReniec param = JsonConvert.DeserializeObject<ParamReniec>(json);
                DocumentoReniecPDF documento = new DocumentoReniecPDF();
                MemoryStream ms = documento.crearConsultaReniecPdf(param);
                documentos.Add(ms);

                // Reporte Cuenta Individual
                if (obj.ASOID != null)
                {
                    RequestCuenta objCI = new RequestCuenta();
                    objCI.asoid = obj.ASOID;
                    HttpClienteCustom httpCliente = new HttpClienteCustom();
                    MemoryStreamCustom streamCustom = httpCliente
                        .HttpClienteMemoryStreamCustom(Constantes.URL_DESCARGAR_CUENTA_INVIDUAL, obj, null, null);
                    documentos.Add(streamCustom.memoryStream);
                }

                // Reporte Resumen FSC
                if (obj.ASOID != null)
                {
                    List<ResumenReporteFsc> responseResumenFSC = httpcliente
                    .HttpCliente<List<ResumenReporteFsc>>(Constantes.URL_REP_RESUMEN_FSC, obj, null, null);
                    if (responseResumenFSC != null && responseResumenFSC.Count > 0)
                    {
                        DocumentoPreResumenFSC reporte = new DocumentoPreResumenFSC();
                        mstream = reporte.crear(responseResumenFSC);
                        documentos.Add(mstream);
                    }
                }

                //Reporte Detalle FSC
                if (obj.ASOID != null && obj.NUMDEU != null && obj.USUARIO != null)
                {

                    DetalleReporteFsc data2 = httpcliente
                    .HttpCliente<DetalleReporteFsc>(Constantes.URL_REP_DETALLE_FSC, obj, null, null);

                    if (data2 != null && data2.CABECERA.Count > 0 && data2.DETALLE.Count > 0)
                    {
                        DocumentoPreDetalleFSC reporte = new DocumentoPreDetalleFSC();
                        mstream = reporte.crear(data2);
                        documentos.Add(mstream);
                    }
                }

                //Reporte Aceptacion
                if (obj.PVSEXPNRO != null)
                {

                    AceptacionExpediente data4 = httpcliente
                    .HttpCliente<AceptacionExpediente>(Constantes.URL_REP_ACEPTACION_EXP, obj, null, null);

                    if (data4 != null)
                    {
                        DocumentoAceptacionExpediente Documento = new DocumentoAceptacionExpediente();
                        mstream = Documento.CrearDocumentoAceptacionExpediente(data4.DETALLE);
                        documentos.Add(mstream);
                    }
                }

                //Reporte de Cronogramas
                if (obj.TIPO != null && obj.ASOID != null && obj.PVSLBENNR != null)
                {
                    List<LidCronoCredCab> data5 = httpcliente
                    .HttpCliente<List<LidCronoCredCab>>(Constantes.URL_REP_CRONOGRAMA_PAGOS, obj, null, null);

                    if (data5 != null && data5.Count > 0)
                    {
                        CronogramaLiquidacion data6 = null;
                        foreach (LidCronoCredCab cre in data5)
                        {
                            data6 = httpcliente
                                    .HttpCliente<CronogramaLiquidacion>(Constantes.URL_REP_CRONOGRAMA_DETALLE, cre, null, null);

                            DocumentoLiqCronogramaCredito reporte = new DocumentoLiqCronogramaCredito();
                            mstream = reporte.DocLiqCronogramaPagos(cre, data6.DETALLE, data6.RESULTOTAL[0]);
                            documentos.Add(mstream);
                        }
                    }
                    else
                    {
                        List<LidCronoCredCab> data7 = httpcliente.HttpCliente<List<LidCronoCredCab>>(Constantes.URL_OBTENER_ASOCIADO, obj, null, null);
                        if (data7 != null && data7.Count > 0)
                        {
                            DocumentoLiqEstadoCuenta reporte = new DocumentoLiqEstadoCuenta();
                            mstream = reporte.DocLiqEstadoCuenta(data7[0]);
                            Response.Clear();
                            Response.ContentType = "application/pdf";
                            Response.AddHeader("Content-Disposition", string.Format("inline;filename={0}", "Estado de cuenta de créditos sin credito vigente.pdf"));
                            Response.BinaryWrite(mstream.ToArray());
                            mstream.Dispose();

                        }

                    }
                }

                //Reporte Validación
                if (obj.ASOID != null && obj.PVSEXPNRO != null)
                {
                    List<LiqValidacion> data7 = httpcliente
                    .HttpCliente<List<LiqValidacion>>(Constantes.URL_REP_VALIDACION_EXP, obj, null, null);

                    if (data7 != null && data7.Count > 0)
                    {
                        foreach (LiqValidacion cre in data7)
                        {
                            DocumentoLiqValidacion reporte = new DocumentoLiqValidacion();
                            mstream = reporte.DocLiqValidacion(cre);
                            documentos.Add(mstream);
                        }
                    }
                }

                using (MemoryStream stream = ObjectUtil.UnirPaginas(documentos))
                {
                    Response.Clear();
                    Response.ContentType = "application/pdf";
                    Response.AddHeader("Content-Disposition", string.Format("inline;filename={0}", "DocumentacionCredito.pdf"));
                    Response.BinaryWrite(stream.ToArray());
                }
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                Response.Clear();
                Response.Write(ExceptionUtil.ExceptionJson(ex));
            }
        }
    }
}