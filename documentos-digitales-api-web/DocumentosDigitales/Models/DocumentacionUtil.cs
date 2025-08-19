using iTextSharp.text;
using iTextSharp.text.pdf;
using log4net;
using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.Configuration;
using System.IO;
using System.Linq;
using System.Net.Http;
using System.Text;
using System.Web.UI.WebControls;

namespace DocumentosDigitales.Models
{
    public class DocumentacionUtil
    {
        readonly log4net.ILog log = log4net.LogManager.GetLogger(
            System.Reflection.MethodBase.GetCurrentMethod().DeclaringType
        );

        public MemoryStream GenerarDocumentosCredito(RequestAsoidCredid request_credito)
        {
            MemoryStream memory_total = new MemoryStream();

            HttpClienteCustom httpcliente = new HttpClienteCustom();
            List<APO201> apos = httpcliente.HttpCliente<List<APO201>>(Constantes.URL_OBTENER_ASOCIADO, request_credito,null,null);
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
            cre301doc.PRESENCIAL = "S";

            List<CRE301_IMPRIME_DOC> documentos = httpcliente.HttpCliente<List<CRE301_IMPRIME_DOC>>(Constantes.URL_LISTAR_DOCUMENTOS_CREDITO_IMPRESION, cre301doc,null,null);
            if (documentos != null && documentos.Count > 0)
            {
                var documento = documentos.ToDictionary(x => x.CODTIPDOC);
                List<MemoryStream> streams = new List<MemoryStream>();
                List<CreditoEntity> list = httpcliente.HttpCliente<List<CreditoEntity>>(Constantes.URL_OBTENER_CREDITO, request_credito, null, null);
                CreditoEntity entity = null;
                if (list != null && list.Count > 0)
                {
                    entity = list[0];
                }
                
                if (documento.ContainsKey("00"))
                {
                    List<SolicitudEntity> solicituds = httpcliente.HttpCliente<List<SolicitudEntity>>(Constantes.URL_OBTENER_SOLICITUD, request_credito, null, null);
                    SolicitudEntity solicitud = null;
                    if (solicituds != null && solicituds.Count > 0)
                    {
                        solicitud = solicituds[0];
                        if (entity != null)
                        {
                            solicitud.FIRMADIGN1 = entity.FIRMADIGN1;
                            solicitud.FIRMADIGN3 = entity.FIRMADIGN3;
                        }
                    }

                    DocumentoSolicitudCredito documentoSolicitudCredito = new DocumentoSolicitudCredito();
                    MemoryStream menStreamSolicitud = documentoSolicitudCredito.crearSolicitudPdf(solicitud);
                    streams.Add(menStreamSolicitud);
                }
                if (documento.ContainsKey("01"))
                {
                    MemoryStream menStreamContrato = null;
                    if (entity.TIPOCANAL == 14)
                    {
                        DocumentoContratoCreditoCafae documentoContratoCreditoCafae = new DocumentoContratoCreditoCafae();
                        menStreamContrato = documentoContratoCreditoCafae.crearContratoCreditoPdf(entity, false);
                        streams.Add(menStreamContrato);
                    }
                    else
                    {
                        DocumentoContratoCreditoV2 documentoContratoCredito = new DocumentoContratoCreditoV2();
                        menStreamContrato = documentoContratoCredito.crearContratoCreditoPdf(entity, false);
                        streams.Add(menStreamContrato);
                    }
                }
                if (documento.ContainsKey("02"))
                {
                    List<CronogramaEntity> cronograma = httpcliente.HttpCliente<List<CronogramaEntity>>(Constantes.URL_OBTENER_CRONOGRAMA, request_credito, null, null);
                    CronogramaEntity cron = null;
                    if (cronograma != null && cronograma.Count > 0)
                    {
                        cron = cronograma[0];
                    }

                    MemoryStream memStreamHojaResumen = null;
                    if (entity.TIPOCANAL == 14)
                    {
                        DocumentoHojaResumenCafae documentoHojaResumen = new DocumentoHojaResumenCafae();
                        memStreamHojaResumen = documentoHojaResumen.crearHojaResumen(entity, cronograma, false);
                        streams.Add(memStreamHojaResumen);
                    }
                    else
                    {
                        DocumentoHojaResumenWebV2 documentoHojaResumen = new DocumentoHojaResumenWebV2();
                        memStreamHojaResumen = documentoHojaResumen.crearHojaResumen(entity, cronograma, false);
                        streams.Add(memStreamHojaResumen);
                    }
                }
                if (documento.ContainsKey("03"))
                {    
                    //lista de combincaciones 
                    List<CreditoEntity> ListCombinacionesAutoDscto = httpcliente.HttpCliente<List<CreditoEntity>>(Constantes.URL_LISTAR_COMBINCACIONES_AUTDSCTO, request_credito, null, null);

                    DocumentoAutorizacionDescuento x = new DocumentoAutorizacionDescuento();
                    MemoryStream memStreamAutorizacionDescuento = x.crearAutorizacionDescuentoPdf(entity, ListCombinacionesAutoDscto, false);
                    streams.Add(memStreamAutorizacionDescuento);
                    streams.Add(memStreamAutorizacionDescuento);
                    
                }
                if (documento.ContainsKey("04") && apo201.ASOTIPID.Equals("CE") && (apo201.REGPENID.Equals("02") || apo201.REGPENID.Equals("04")))
                {
                    if (entity != null && apos != null)
                    {
                        entity.REGPENDES = apos[0].REGPENDES;
                        entity.REGPENID = apos[0].REGPENID;
                    }
                    DocumentoAutorizacionDescuentoCEyONP x = new DocumentoAutorizacionDescuentoCEyONP();
                    MemoryStream memStreamAutorizacionDescuento = x.crearAutorizacionPdf(entity, apo201.PRESTACION, false );
                    streams.Add(memStreamAutorizacionDescuento);
                    streams.Add(memStreamAutorizacionDescuento);
                }
                if (documento.ContainsKey("05"))
                {
                    MemoryStream memStreamPagare = null;
                    if (entity.TIPOCANAL == 14)
                    {
                        DocumentoPagareCafae documentoPagare = new DocumentoPagareCafae();
                        memStreamPagare = documentoPagare.crearPagarePdf(entity, false);
                        streams.Add(memStreamPagare);
                    }
                    else
                    {
                        DocumentoPagare documentoPagare = new DocumentoPagare();
                        memStreamPagare = documentoPagare.crearPagarePdf(entity, false);
                        streams.Add(memStreamPagare);
                    }
                }
                if (documento.ContainsKey("08"))
                {
                    if (entity != null && entity.NRONABO != null)
                    {
                        List<CronogramaEntity> cronograma = httpcliente.HttpCliente<List<CronogramaEntity>>(Constantes.URL_OBTENER_CUOTAS_COBRANZA, entity, null, null);
                        CronogramaEntity cron = null;
                        if (cronograma != null && cronograma.Count > 0)
                        {
                            cron = cronograma[0];
                        }

                        List<PagoEntity> pagos = httpcliente.HttpCliente<List<PagoEntity>>(Constantes.URL_OBTENER_PAGOS_ABONO, entity, null, null);
                        DocumentoNotaAbono documentoNotaAbono = new DocumentoNotaAbono();
                        MemoryStream memStreamPagare = documentoNotaAbono.crearNotaAbono(entity, pagos, cronograma);
                        streams.Add(memStreamPagare);
                    }
                }

                if (documento.ContainsKey("12"))
                {
                    if (entity != null && entity.MONCOMDEU > 0)
                    {
                        RequestCompraDeuda objCD = new RequestCompraDeuda();
                        objCD.ASOID = entity.ASOID;
                        objCD.CREDID = entity.CREDID;
                        List<CompraDeudaEntity> compras = httpcliente.HttpCliente<List<CompraDeudaEntity>>(Constantes.URL_OBTENER_COMPRA_DEUDA, objCD, null, null);

                        MemoryStream memStreamCompras = null;
                        if (entity.TIPOCANAL == 14 && (entity.TIPCREID.Equals("D4") || entity.TIPCREID.Equals("D5") || entity.TIPCREID.Equals("D6")))
                        {
                            DocumentoAutorizacionPagoDeudaDesembolsoCafae docCD = new DocumentoAutorizacionPagoDeudaDesembolsoCafae();
                            memStreamCompras = docCD.crear(entity, compras, false);
                            streams.Add(memStreamCompras);
                        }
                        else
                        {
                            DocumentoAutorizacionPagoDeudaDesembolso doc = new DocumentoAutorizacionPagoDeudaDesembolso();
                            memStreamCompras = doc.crear(entity, compras, false);
                            streams.Add(memStreamCompras);
                        }
                    }
                }
                if (documento.ContainsKey("11"))
                {
                    if (entity != null && entity.MONCOMDEU > 0)
                    {
                        MemoryStream mstr = null;
                        if (entity.TIPOCANAL == 14 && (entity.TIPCREID.Equals("D4") || entity.TIPCREID.Equals("D5") || entity.TIPCREID.Equals("D6")))
                        {
                            DocumentoConvenioCompraDeudaCafae docConvCompDeuda = new DocumentoConvenioCompraDeudaCafae();
                            mstr = docConvCompDeuda.crear(entity, false);
                            streams.Add(mstr);
                        }
                        else
                        {
                            DocumentoConvenioCompraDeuda docConvCompDeuda = new DocumentoConvenioCompraDeuda();
                            mstr = docConvCompDeuda.crear();
                            streams.Add(mstr);
                        }
                    }
                }

                if (documento.ContainsKey("14") && (entity.TIPCREID.Equals("F1") || entity.TIPCREID.Equals("F2"))) { 
                    DocumentoFormacionTerminosCondicionesV3 doc = new DocumentoFormacionTerminosCondicionesV3();//MMUCHA
                    MemoryStream memStream = doc.crear(entity, false);
                    streams.Add(memStream);

                }
                if (documento.ContainsKey("15") &&  ObjectUtil.GetStringOrEmpty(entity.CF_ENTIDAD_ORIGEN).Equals("N") && (entity.TIPCREID.Equals("F1") || entity.TIPCREID.Equals("F2")))
                {
                    DocumentoFormacionAutorizacionDesembolso doc = new DocumentoFormacionAutorizacionDesembolso();
                    MemoryStream memStream = doc.crear(entity, false);
                    streams.Add(memStream);

                }
                
                if (documento.ContainsKey("16") && (entity.TIPCREID.Equals("F1") || entity.TIPCREID.Equals("F2")))
                {
                    DocumentoFormacionAdendaConvenioV3 doc = new DocumentoFormacionAdendaConvenioV3(); //MMUCHA
                    MemoryStream memStream = doc.crear(entity, false);
                    streams.Add(memStream);
                }

                if (documento.ContainsKey("17"))
                {
                    if (entity.TIPOCANAL == 14)
                    {
                        DocumentoDeclaJuradaCafae declaJurada = new DocumentoDeclaJuradaCafae();
                        MemoryStream memStream = declaJurada.crearDeclaJurada(entity, false);
                        streams.Add(memStream);
                    }
                }
                if (documento.ContainsKey("18"))
                {
                    if (entity.TIPOCANAL == 14)
                    {
                        DocumentoSeguroDesgravamenCafae seguroDesgravamen = new DocumentoSeguroDesgravamenCafae();
                        MemoryStream memStream = seguroDesgravamen.crearSeguroDesgravamenPdf(entity, false);
                        streams.Add(memStream);
                    }
                }

                //UNIR TODO LOS DOCUMENTOS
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
            }

            return memory_total;
        }
        public string grabarintento(RequestAsoidCredid obj)
        {
            HttpClienteCustom httpcliente = new HttpClienteCustom();
            return httpcliente.HttpCliente(Constantes.URL_GUARDAR_INTENTO, obj);
        }
        public ResponseReconocimiento GenerarDocumentosCreditoFileDigital(RequestReconocimientoFacial request_credito, bool facial, out MemoryStream archivo,bool reemplazar)
        {
            archivo = null;
            ResponseReconocimiento respuesta = new ResponseReconocimiento();
            HttpClienteCustom httpcliente = new HttpClienteCustom();
            List<APO201> apos = httpcliente.HttpCliente<List<APO201>>(Constantes.URL_OBTENER_ASOCIADO, request_credito, null, null);         
             

            APO201 apo201 = null;
            if (apos != null && apos.Count > 0)
            {
                apo201 = apos[0];
            }
            if (apo201 == null)
            {
                respuesta.MENSAJE = "PROBLEMAS AL OBTENER DATOS DEL DOCENTE";
                return respuesta;
            }
            if (apo201 != null && apo201.MENSAJE != null)
            {
                respuesta.MENSAJE = apo201.MENSAJE;
                return respuesta;
            }

            decimal total_intento = 0;
            FacialResponse fac = null;
            if (!reemplazar && facial)
            {
                List<CRE_PAR_GEN_SIS> lista_parametros = httpcliente.HttpCliente<List<CRE_PAR_GEN_SIS>>(Constantes.URL_OBTENER_PARAMETRO, null,null,null);
                if (lista_parametros != null && lista_parametros.Count > 0)
                {
                    CRE_PAR_GEN_SIS cre = lista_parametros[0];
                    if (cre.mensaje != null)
                    {
                        respuesta.MENSAJE = cre.mensaje;
                        return respuesta;
                    }
                    total_intento = cre.CANINTFAC;
                }

                FacialRequest obj = new FacialRequest();
                obj.nuDni = apo201.ASODNI;
                obj.CORTAR = request_credito.CORTAR;
                obj.USUREG = request_credito.USUREG;
                obj.CODAPLI = request_credito.CODAPLI;
                obj.capturaFacial = request_credito.capturaFacial;
                obj.PROCESO = request_credito.PROCESO;
                obj.MOBILE = request_credito.MOBILE;
                obj.PHONE = request_credito.PHONE;
                obj.CODARECARCONS = request_credito.CODARECARCONS;
                obj.DISPOSITIVO = request_credito.DISPOSITIVO;
                obj.LATITUDE = request_credito.LATITUDE;
                obj.LONGITUDE = request_credito.LONGITUDE;
                obj.OS = request_credito.OS;
                obj.TABLET = request_credito.TABLET;
                obj.UA = request_credito.UA;
                obj.USERAGENT = request_credito.USERAGENT;
                obj.CODOPCION = request_credito.CODOPCION;

                if (ConfigurationManager.AppSettings.Get("PRODUCCION_BIO_FACIAL").Equals("S"))
                {
                    fac = httpcliente.HttpCliente<FacialResponse>(Constantes.URL_VERIFICAR_FACIAL, obj,null,null);
                    if (fac.MENSAJE!=null)
                    {
                        respuesta.INTENTOFALTANTE = Convert.ToInt32(total_intento);
                        respuesta.MENSAJE = fac.MENSAJE;
                        return respuesta;
                    }
                }
                else
                {
                    fac = new FacialResponse();
                    fac.IDENTIFICACION = true;
                    fac.CODBIOFACIAL = 392;
                    fac.FECREG = "01/12/2020 10:00:11";
                    fac.TOKEN = "EF8C1C77740E6DDE";
                }
            }
            else
            {
                fac = new FacialResponse();
                fac.IDENTIFICACION = true;
            }

            RequestAsoidCredid requestAsoidCredid = new RequestAsoidCredid()
            {
                ASOID = request_credito.ASOID,
                CREDID = request_credito.CREDID
            };
            if (fac != null && fac.IDENTIFICACION)
            {
                ResponseIntento obj_intento = new ResponseIntento();
                if (!reemplazar && facial)
                {
                    string json_guardar = grabarintento(requestAsoidCredid);
                    obj_intento = JsonConvert.DeserializeObject<ResponseIntento>(json_guardar);
                    if (obj_intento != null && obj_intento.MENSAJE != null)
                    {
                        return respuesta;
                    }
                }

                List<CreditoEntity> list = httpcliente.HttpCliente<List<CreditoEntity>>(Constantes.URL_OBTENER_CREDITO, requestAsoidCredid, null,null);
                CreditoEntity entity = null;
                if (list != null && list.Count > 0)
                {
                    entity = list[0];
                }
                if (entity == null)
                {
                    respuesta.MENSAJE = "PROBLEMAS AL OBTENER EL CRÉDITO";
                    return respuesta;
                }
                if (entity != null && entity.MENSAJE != null)
                {
                    respuesta.MENSAJE = entity.MENSAJE;
                    return respuesta;
                }
                if (reemplazar && facial)
                {
                    // OBTENER DATOS DEL RECONOCIMIENTO FACIAL
                    fac.CODBIOFACIAL = entity.CODBIOFACIAL;
                    List<FacialResponse> facials = httpcliente.HttpCliente<List<FacialResponse>>(Constantes.URL_OBTENER_RECONOCIMIENTO_FACIAL, fac, null, null);
                    if (facials != null && facials.Count > 0)
                    {
                        fac = facials[0];
                    }
                    if (fac == null) { 
                        respuesta.MENSAJE = "PROBLEMAS AL OBTENER LOS DATOS DEL RECONOCIMIENTO FACIAL";
                        return respuesta;
                    }
                    if (fac != null && fac.MENSAJE != null)
                    {
                        respuesta.MENSAJE = fac.MENSAJE;
                        return respuesta;
                    }
                }
                if (facial) {
                    byte[] bytes_foto = null;
                    try
                    {
                        MemoryStream _ms = httpcliente.HttpClienteMemoryStream(Constantes.URL_OBTENER_FOTO, fac);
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
                        return respuesta;
                    }

                    entity.FOTO = bytes_foto;
                    entity.TOKEN = fac.TOKEN;
                    entity.FECREG_FIRMA_BIO = fac.FECREG;
                }
                

                CRE301_IMPRIME_DOC cre301doc = new CRE301_IMPRIME_DOC();
                cre301doc.ASOTIPID = apo201.ASOTIPID;
                cre301doc.REGPENID = apo201.REGPENID;
                cre301doc.PRESENCIAL = "N";

                List<CRE301_IMPRIME_DOC> documentos = httpcliente.HttpCliente<List<CRE301_IMPRIME_DOC>>(Constantes.URL_LISTAR_DOCUMENTOS_CREDITO_IMPRESION, cre301doc, null, null);
                CRE301_IMPRIME_DOC doc = null;
                if (documentos != null && documentos.Count > 0)
                {
                    doc = documentos[0];
                }
                if (documentos == null)
                {
                    respuesta.MENSAJE = "NO HAY DOCUMENTOS CONFIGURADOS";
                    return respuesta;
                }
                if (doc == null)
                {
                    respuesta.MENSAJE = "NO HAY DOCUMENTOS CONFIGURADOS";
                    return respuesta;
                }
                if (doc != null && doc.MENSAJE != null)
                {
                    respuesta.MENSAJE = doc.MENSAJE;
                    return respuesta;
                }

                if (documentos != null && documentos.Count > 0)
                {
                    var content = new MultipartFormDataContent();
                    var documento = documentos.ToDictionary(x => x.CODTIPDOC);
                    List<MemoryStream> streams = new List<MemoryStream>();

                    //CONTRATO DEL CRÉDITO
                    if (documento.ContainsKey("00"))
                    {
                        List<SolicitudEntity> solicituds = httpcliente.HttpCliente<List<SolicitudEntity>>(Constantes.URL_OBTENER_SOLICITUD, request_credito, null, null);
                        SolicitudEntity solicitud = null;
                        if (solicituds != null && solicituds.Count > 0)
                        {
                            solicitud = solicituds[0];
                            if (entity != null)
                            {
                                solicitud.FIRMADIGN1 = entity.FIRMADIGN1;
                                solicitud.FIRMADIGN3 = entity.FIRMADIGN3;
                                solicitud.FOTO = entity.FOTO;
                                solicitud.TOKEN = entity.TOKEN;
                                solicitud.FECREG_FIRMA_BIO = entity.FECREG_FIRMA_BIO;
                                solicitud.TIPOCANAL = entity.TIPOCANAL;
                                solicitud.FIRMA_DIG_GG = entity.FIRMA_DIG_GG;
                            }
                        }

                        DocumentoSolicitudCredito documentoSolicitudCredito = new DocumentoSolicitudCredito();
                        MemoryStream menStreamSolicitud = documentoSolicitudCredito.crearSolicitudPdf(solicitud, facial);
                        streams.Add(menStreamSolicitud);

                        HttpContent fileContent = new ByteArrayContent(menStreamSolicitud.ToArray());
                        fileContent.Headers.ContentDisposition = new System.Net.Http.Headers.ContentDispositionHeaderValue("attachment") { Name = "file_solicitud_credito", FileName = new string(Encoding.UTF8.GetBytes("solicitud.pdf").Select(y => (char)y).ToArray()) };
                        content.Add(fileContent);
                    }                    
                    if (documento.ContainsKey("01"))
                    {
                        MemoryStream menStreanContrato = null;
                        if (entity.TIPOCANAL == 14)
                        {
                            DocumentoContratoCreditoCafae documentoContratoCreditoCafae = new DocumentoContratoCreditoCafae();
                            menStreanContrato = documentoContratoCreditoCafae.crearContratoCreditoPdf(entity, facial);
                            streams.Add(menStreanContrato);
                        }                       
                        else
                        {
                            DocumentoContratoCreditoV2 documentoContratoCredito = new DocumentoContratoCreditoV2();
                            menStreanContrato = documentoContratoCredito.crearContratoCreditoPdf(entity, facial);
                            streams.Add(menStreanContrato);
                        }

                        HttpContent fileContent = new ByteArrayContent(menStreanContrato.ToArray());
                        fileContent.Headers.ContentDisposition = new System.Net.Http.Headers.ContentDispositionHeaderValue("attachment") { Name = "file_contrato_credito", FileName = new string(Encoding.UTF8.GetBytes("contrato.pdf").Select(y => (char)y).ToArray())};
                        content.Add(fileContent); 
                    }
                    if (documento.ContainsKey("02"))
                    {
                        List<CronogramaEntity> cronograma = httpcliente.HttpCliente<List<CronogramaEntity>>(Constantes.URL_OBTENER_CRONOGRAMA, request_credito, null, null);
                        CronogramaEntity cron = null;
                        if (cronograma != null && cronograma.Count > 0)
                        {
                            cron = cronograma[0];
                        }
                        if (cron == null)
                        {
                            respuesta.MENSAJE = "PROBLEMAS AL OBTENER EL CRONOGRAMA";
                            return respuesta;
                        }
                        if (cron != null && cron.MENSAJE != null)
                        {
                            respuesta.MENSAJE = entity.MENSAJE;
                            return respuesta;
                        }

                        MemoryStream memStreamHojaResumen = null;
                        if (entity.TIPOCANAL == 14)
                        {
                            DocumentoHojaResumenCafae documentoHojaResumen = new DocumentoHojaResumenCafae();
                            memStreamHojaResumen = documentoHojaResumen.crearHojaResumen(entity, cronograma, facial);
                            streams.Add(memStreamHojaResumen);
                        }                       
                        else
                        {
                            DocumentoHojaResumenWebV2 documentoHojaResumen = new DocumentoHojaResumenWebV2();
                            memStreamHojaResumen = documentoHojaResumen.crearHojaResumen(entity, cronograma, facial);
                            streams.Add(memStreamHojaResumen);
                        }

                        HttpContent fileContent = new ByteArrayContent(memStreamHojaResumen.ToArray());
                        fileContent.Headers.ContentDisposition = new System.Net.Http.Headers.ContentDispositionHeaderValue("attachment") { Name = "file_hoja_resumen", FileName = new string(Encoding.UTF8.GetBytes("hoja de resumen.pdf").Select(y => (char)y).ToArray())};
                        content.Add(fileContent);
                    }
                    if (documento.ContainsKey("03"))
                    {
                        //lista de combincaciones 
                        List<CreditoEntity> ListCombinacionesAutoDscto = httpcliente.HttpCliente<List<CreditoEntity>>(Constantes.URL_LISTAR_COMBINCACIONES_AUTDSCTO, request_credito, null, null);

                        DocumentoAutorizacionDescuento x = new DocumentoAutorizacionDescuento();
                        MemoryStream memStreamAutorizacionDescuento = x.crearAutorizacionDescuentoPdf(entity, ListCombinacionesAutoDscto, facial);
                      
                        string NameAutorizacion = "file_carta_autorizacion";
                        string FileNameAutorizacion = "carta de autorizacion planilla.pdf";
                        streams.Add(memStreamAutorizacionDescuento);
                        HttpContent fileContent = new ByteArrayContent(memStreamAutorizacionDescuento.ToArray());
                        fileContent.Headers.ContentDisposition = new System.Net.Http.Headers.ContentDispositionHeaderValue("attachment") { Name = NameAutorizacion, FileName = new string(Encoding.UTF8.GetBytes(FileNameAutorizacion).Select(y => (char)y).ToArray())};
                        content.Add(fileContent); 
                    }
                    if (documento.ContainsKey("04"))
                    {
                        if (apo201.ASOTIPID.Equals("CE") && (apo201.REGPENID.Equals("02") || apo201.REGPENID.Equals("04")) )                          
                        {
                            string NameAutorizacion = "file_carta_autorizacion_onp";
                            string FileNameAutorizacion = "carta de autorizacion onp.pdf";

                            if (entity.NROAUTONP != null && !entity.NROAUTONP.Equals(""))
                            {
                                entity.REGPENDES = apos[0].REGPENDES;
                                entity.REGPENID = apos[0].REGPENID;
                                DocumentoAutorizacionDescuentoCEyONP x = new DocumentoAutorizacionDescuentoCEyONP();
                                MemoryStream memStreamAutorizacionDescuento = x.crearAutorizacionPdf(entity, apo201.PRESTACION, facial);                                
                                streams.Add(memStreamAutorizacionDescuento);
                                HttpContent fileContent = new ByteArrayContent(memStreamAutorizacionDescuento.ToArray());
                                fileContent.Headers.ContentDisposition = new System.Net.Http.Headers.ContentDispositionHeaderValue("attachment") { Name = NameAutorizacion, FileName = new string(Encoding.UTF8.GetBytes(FileNameAutorizacion).Select(y => (char)y).ToArray()) };
                                content.Add(fileContent);
                            }
                            else
                            {
                                RequestTipoDocCredito ent = new RequestTipoDocCredito();
                                ent.ASOID = request_credito.ASOID;
                                ent.CREDID = request_credito.CREDID;
                                ent.CODTIPDOC = "04";
                                MemoryStream memAutoDescto = httpcliente.HttpClienteMemoryStream(Constantes.URL_OBTENER_DOCUMENTOS_CREDITO_TIPO, ent);
                                if (memAutoDescto != null && memAutoDescto.ToArray() != null && memAutoDescto.ToArray().Length > 0)
                                {
                                    streams.Add(memAutoDescto);
                                    HttpContent fileContent = new ByteArrayContent(memAutoDescto.ToArray());
                                    fileContent.Headers.ContentDisposition = new System.Net.Http.Headers.ContentDispositionHeaderValue("attachment") { Name = NameAutorizacion, FileName = new string(Encoding.UTF8.GetBytes(FileNameAutorizacion).Select(y => (char)y).ToArray())};
                                    content.Add(fileContent);
                                }
                            }
                        }                       
                    }                        
                    if (documento.ContainsKey("05"))
                    {
                        MemoryStream memStreamPagare = null;
                        if (entity.TIPOCANAL == 14)
                        {
                            DocumentoPagareCafae documentoPagare = new DocumentoPagareCafae();
                            memStreamPagare = documentoPagare.crearPagarePdf(entity, facial);
                            streams.Add(memStreamPagare);
                        }
                        else
                        {
                            DocumentoPagare documentoPagare = new DocumentoPagare();
                            memStreamPagare = documentoPagare.crearPagarePdf(entity, facial);
                            streams.Add(memStreamPagare);
                        }

                        HttpContent fileContent = new ByteArrayContent(memStreamPagare.ToArray());
                        fileContent.Headers.ContentDisposition = new System.Net.Http.Headers.ContentDispositionHeaderValue("attachment") { Name = "file_pagare", FileName = new string(Encoding.UTF8.GetBytes("pagare.pdf").Select(y => (char)y).ToArray())};
                        content.Add(fileContent);
                    }
                    if (documento.ContainsKey("08"))
                    {
                        if (entity.NRONABO != null)
                        {
                            List<CronogramaEntity> cronograma = httpcliente.HttpCliente<List<CronogramaEntity>>(Constantes.URL_OBTENER_CUOTAS_COBRANZA, entity, null, null);
                            CronogramaEntity cron = null;
                            if (cronograma != null && cronograma.Count > 0)
                            {
                                cron = cronograma[0];
                            }

                            List<PagoEntity> pagos = httpcliente.HttpCliente<List<PagoEntity>>(Constantes.URL_OBTENER_PAGOS_ABONO, entity, null, null);
                            DocumentoNotaAbono documentoNotaAbono = new DocumentoNotaAbono();
                            MemoryStream memStreamNotaAbono = documentoNotaAbono.crearNotaAbono(entity, pagos, cronograma, facial);
                            streams.Add(memStreamNotaAbono);
                            HttpContent fileContent = new ByteArrayContent(memStreamNotaAbono.ToArray());
                            fileContent.Headers.ContentDisposition = new System.Net.Http.Headers.ContentDispositionHeaderValue("attachment") { Name = "file_notaabono", FileName = new string(Encoding.UTF8.GetBytes("NotaAbono.pdf").Select(y => (char)y).ToArray())};
                            content.Add(fileContent);
                        }
                    }
                    if (documento.ContainsKey("12"))
                    {
                        if (entity.CODCOMDEU != null)
                        {
                            RequestCompraDeuda objCD = new RequestCompraDeuda();
                            objCD.CREDID = entity.CREDID;
                            objCD.ASOID = entity.ASOID;
                            List<CompraDeudaEntity> compras = httpcliente.HttpCliente<List<CompraDeudaEntity>>(Constantes.URL_OBTENER_COMPRA_DEUDA, objCD, null, null);
                            MemoryStream memStreamCompras = null;

                            if (entity.TIPOCANAL == 14 && (entity.TIPCREID.Equals("D4") || entity.TIPCREID.Equals("D5") || entity.TIPCREID.Equals("D6")))
                            {
                                DocumentoAutorizacionPagoDeudaDesembolsoCafae docCD = new DocumentoAutorizacionPagoDeudaDesembolsoCafae();
                                memStreamCompras = docCD.crear(entity, compras, facial);
                                streams.Add(memStreamCompras);
                            }
                            else
                            {
                                DocumentoAutorizacionPagoDeudaDesembolso docCD = new DocumentoAutorizacionPagoDeudaDesembolso();
                                memStreamCompras = docCD.crear(entity, compras, facial);
                                streams.Add(memStreamCompras);
                            }
                            HttpContent fileContent = new ByteArrayContent(memStreamCompras.ToArray());
                            fileContent.Headers.ContentDisposition = new System.Net.Http.Headers.ContentDispositionHeaderValue("attachment") { Name = "file_pagodeuda", FileName = new string(Encoding.UTF8.GetBytes("AutorizacionPagoDeuda.pdf").Select(y => (char)y).ToArray()) };
                            content.Add(fileContent);
                        }
                    }
                    if (documento.ContainsKey("11"))
                    {
                        MemoryStream memStramDocCompraDeuda = null;

                        if (entity.CODCOMDEU != null)
                        {
                            if (entity.TIPOCANAL == 14 && (entity.TIPCREID.Equals("D4") || entity.TIPCREID.Equals("D5") || entity.TIPCREID.Equals("D6")))
                            {
                                DocumentoConvenioCompraDeudaCafae docConvCompDeuda = new DocumentoConvenioCompraDeudaCafae();
                                memStramDocCompraDeuda = docConvCompDeuda.crear(entity, facial);
                                streams.Add(memStramDocCompraDeuda);
                            }
                            else
                            {
                                DocumentoConvenioCompraDeuda docConvCompDeuda = new DocumentoConvenioCompraDeuda();
                                memStramDocCompraDeuda = docConvCompDeuda.crear();
                                streams.Add(memStramDocCompraDeuda);
                            }
                            HttpContent fileContent = new ByteArrayContent(memStramDocCompraDeuda.ToArray());
                            fileContent.Headers.ContentDisposition = new System.Net.Http.Headers.ContentDispositionHeaderValue("attachment") { Name = "file_compradeuda", FileName = new string(Encoding.UTF8.GetBytes("DocumentoCompraDeuda.pdf").Select(y => (char)y).ToArray()) };
                            content.Add(fileContent);
                        }
                    }
                    if (documento.ContainsKey("10"))
                    {
                        RequestTipoDocCredito ent = new RequestTipoDocCredito();
                        ent.ASOID = request_credito.ASOID;
                        ent.CREDID = request_credito.CREDID;
                        ent.CODTIPDOC = "10";
                        MemoryStream mem = httpcliente.HttpClienteMemoryStream(Constantes.URL_OBTENER_DOCUMENTOS_CREDITO_TIPO, ent);
                        if(mem!=null && mem.ToArray() != null && mem.ToArray().Length>0)
                        {
                            streams.Add(mem);
                            HttpContent fileContent = new ByteArrayContent(mem.ToArray());
                            fileContent.Headers.ContentDisposition = new System.Net.Http.Headers.ContentDispositionHeaderValue("attachment") { Name = "file_autorizacion_firma_bio", FileName = new string(Encoding.UTF8.GetBytes("DocumentoAutorizacionFirmaDigital.pdf").Select(y => (char)y).ToArray())};
                            content.Add(fileContent);
                        }
                    }
                    if (documento.ContainsKey("13"))
                    {
                        RequestLpdp requestLpdp = new RequestLpdp() { ASODNI = apo201.ASODNI, MODULO = "CREDITOS" };
                        string resp = httpcliente.HttpCliente(Constantes.URL_OBTENERESTADOLPDPXUNIDAD, requestLpdp);
                        Mensaje men = JsonConvert.DeserializeObject<Mensaje>(resp);

                        if (men != null && men.ICONO == 1 && men.MENSAJE.Equals("S")){
                            DocumentoLPDP documentoLpdp = new DocumentoLPDP();
                            MemoryStream menStreamLpdp = documentoLpdp.crearLpdpPdf(entity, facial);
                            streams.Add(menStreamLpdp);

                            HttpContent fileContent = new ByteArrayContent(menStreamLpdp.ToArray());
                            fileContent.Headers.ContentDisposition = new System.Net.Http.Headers.ContentDispositionHeaderValue("attachment") { Name = "file_lpdp", FileName = new string(Encoding.UTF8.GetBytes("lpdp.pdf").Select(y => (char)y).ToArray()) };
                            content.Add(fileContent);
                        }
                    }
                    if (documento.ContainsKey("14") && (entity.TIPCREID.Equals("F1") || entity.TIPCREID.Equals("F2")))
                    {
                        DocumentoFormacionTerminosCondicionesV3 docForTerCon = new DocumentoFormacionTerminosCondicionesV3();//MMUCHA
                        MemoryStream memStream = docForTerCon.crear(entity, facial);
                        streams.Add(memStream);

                        HttpContent fileContent = new ByteArrayContent(memStream.ToArray());
                        fileContent.Headers.ContentDisposition = new System.Net.Http.Headers.ContentDispositionHeaderValue("attachment") { Name = "file_formacion_termino_condiciones", FileName = new string(Encoding.UTF8.GetBytes("DocumentoFormacionTermCond.pdf").Select(y => (char)y).ToArray()) };
                        content.Add(fileContent);
                    }
                    if (documento.ContainsKey("15") && ObjectUtil.GetStringOrEmpty(entity.CF_ENTIDAD_ORIGEN).Equals("N") && (entity.TIPCREID.Equals("F1") || entity.TIPCREID.Equals("F2")))
                    {
                        DocumentoFormacionAutorizacionDesembolso docForAutDes = new DocumentoFormacionAutorizacionDesembolso();
                        MemoryStream memStream = docForAutDes.crear(entity, facial);
                        streams.Add(memStream);

                        HttpContent fileContent = new ByteArrayContent(memStream.ToArray());
                        fileContent.Headers.ContentDisposition = new System.Net.Http.Headers.ContentDispositionHeaderValue("attachment") { Name = "file_formacion_auto_desembolso", FileName = new string(Encoding.UTF8.GetBytes("DocumentoFormacionAutDesem.pdf").Select(y => (char)y).ToArray()) };
                        content.Add(fileContent);
                    }

                    if (documento.ContainsKey("16") && (entity.TIPCREID.Equals("F1") || entity.TIPCREID.Equals("F2")))
                    {
                        DocumentoFormacionAdendaConvenioV3 docForAdeCon = new DocumentoFormacionAdendaConvenioV3();
                        MemoryStream memStream = docForAdeCon.crear(entity, facial);
                        streams.Add(memStream);

                        HttpContent fileContent = new ByteArrayContent(memStream.ToArray());
                        fileContent.Headers.ContentDisposition = new System.Net.Http.Headers.ContentDispositionHeaderValue("attachment") { Name = "file_formacion_adenda_convenio", FileName = new string(Encoding.UTF8.GetBytes("DocumentoFormacionAdendaConvenio.pdf").Select(y => (char)y).ToArray()) };
                        content.Add(fileContent);
                    }
                    if (documento.ContainsKey("17"))
                    {
                        if (entity.TIPOCANAL == 14 )
                        {
                            DocumentoDeclaJuradaCafae declaJurada = new DocumentoDeclaJuradaCafae();
                            MemoryStream memStream = declaJurada.crearDeclaJurada(entity, facial);
                            streams.Add(memStream);

                            HttpContent fileContent = new ByteArrayContent(memStream.ToArray());
                            fileContent.Headers.ContentDisposition = new System.Net.Http.Headers.ContentDispositionHeaderValue("attachment") { Name = "file_declaracion_jurada", FileName = new string(Encoding.UTF8.GetBytes("DeclaracionJuarada.pdf").Select(y => (char)y).ToArray()) };
                            content.Add(fileContent);
                        }
                    }
                    if (documento.ContainsKey("18"))
                    {
                        if (entity.TIPOCANAL == 14 )
                        {
                            DocumentoSeguroDesgravamenCafae seguroDesgravamen = new DocumentoSeguroDesgravamenCafae();
                            MemoryStream memStream = seguroDesgravamen.crearSeguroDesgravamenPdf(entity, facial);
                            streams.Add(memStream);

                            HttpContent fileContent = new ByteArrayContent(memStream.ToArray());
                            fileContent.Headers.ContentDisposition = new System.Net.Http.Headers.ContentDispositionHeaderValue("attachment") { Name = "file_seguro_desgravamen", FileName = new string(Encoding.UTF8.GetBytes("SeguroDesgravamen.pdf").Select(y => (char)y).ToArray()) };
                            content.Add(fileContent);
                        }
                    }
                 

                    MemoryStream memory_total = new MemoryStream();
                    //UNIR TODO LOS DOCUMENTOS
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
                    if (memory_total.ToArray().Length > 0)
                    {
                        HttpContent fileContent = new ByteArrayContent(memory_total.ToArray());
                        fileContent.Headers.ContentDisposition = new System.Net.Http.Headers.ContentDispositionHeaderValue("attachment") { Name = "documentos", FileName = new string(Encoding.UTF8.GetBytes(apo201.ASODNI + ".pdf").Select(y => (char)y).ToArray())};
                        content.Add(fileContent);
                        archivo = memory_total;
                    }
                    if (facial)
                    {
                        content.Add(new StringContent(ObjectUtil.GetStringOrEmpty(request_credito.OPCION)), "OPCION");
                        content.Add(new StringContent(request_credito.USUREG), "USUREG");
                        content.Add(new StringContent(request_credito.ASOID), "ASOID");
                        content.Add(new StringContent(request_credito.CREDID), "CREDID");
                        content.Add(new StringContent(apo201.ASODNI + ".pdf"), "DOCUMENTOS");
                        content.Add(new StringContent(ObjectUtil.GetStringOrEmpty(fac.CODBIOFACIAL)), "CODBIOFACIAL");
                        if(fac.TOKEN!=null)
                            content.Add(new StringContent(fac.TOKEN), "TOKEN");
                        if (request_credito.RECOGERDOC != null)
                            content.Add(new StringContent(request_credito.RECOGERDOC), "RECOGERDOC");

                        if (reemplazar)
                        {
                            respuesta = httpcliente.HttpClienteMultipart<ResponseReconocimiento>(Constantes.URL_ACTUALIZAR_DOCUMENTOS_DIGITALES, content, null, null);
                        }
                        else
                        {
                            Mensaje men = httpcliente.HttpClienteMultipart<Mensaje>(Constantes.URL_PROCESAR_DIGITAL, content, null, null);
                            respuesta.ICONO = men.ICONO;
                            respuesta.MENSAJE = men.MENSAJE;
                            respuesta.INTENTO = 1;
                            respuesta.INTENTOFALTANTE = Convert.ToInt16(total_intento - obj_intento.NROINTENTO);
                        }
                    }
                }
            }
            else
            {
                if (facial)
                {
                    //Identificacion es false y reniec no validó la imagen (Contabiliza un intento)
                    string json_guardar = grabarintento(requestAsoidCredid);
                    ResponseIntento obj_intento = JsonConvert.DeserializeObject<ResponseIntento>(json_guardar);
                    if (obj_intento != null && obj_intento.MENSAJE != null)
                    {
                        return respuesta;
                    }

                    int intentos=0  ;
                    if (obj_intento != null)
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
                }
            }
            return respuesta;
        }
       public static string getNombreAnio() {
            HttpClienteCustom httpcliente = new HttpClienteCustom();
            CRE_TABLA_PARAMETRO request = new CRE_TABLA_PARAMETRO();
            string nombreanio = "";
            request.OPCION = "2";
            request.CODTAB = "SYS";
            request.CODDET = "ANIONOM";
            string json_param = httpcliente.HttpCliente(Constantes.URL_OBTENER_PARAMETRO_GENERAL, request);

            List<CRE_TABLA_PARAMETRO> lista_parametros = JsonConvert.DeserializeObject<List<CRE_TABLA_PARAMETRO>>(json_param);
            if (lista_parametros != null && lista_parametros.Count > 0)
            {
                CRE_TABLA_PARAMETRO parametro = lista_parametros[0];
                if (parametro.MENSAJE != null)
                {
                    throw new Exception(parametro.MENSAJE);
                }
                nombreanio = ObjectUtil.GetStringOrEmpty(parametro.VALDES1);
            }
            return nombreanio;
        }
    }
}