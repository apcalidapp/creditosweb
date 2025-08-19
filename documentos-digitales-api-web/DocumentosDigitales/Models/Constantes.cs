using System;
using System.Collections.Generic;
using System.Configuration;
using System.Linq;
using System.Net;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class Constantes
    {
        public const string MENSAJE_ERROR_EQUIPO_REMOTO = "NO SE PUEDE ESTABLECER CONEXIÓN CON EL SERVICIO REMOTO";
        public const string MENSAJE_ERROR_RESPUESTA_EQUIPO_REMOTO = "MENSAJE DE ERROR EN LA RESPUESTA DEL SERVICIO REMOTO";
        public const string OCURRIDO_PROBLEMA_SERVIDOR = "HA OCURRIDO UN PROBLEMA CON EL SERVIDOR";
        public const string CODAPLI = "006";
        public const string NOMBRE_APLICACION = "DocumentosDigitales";

        public readonly static string SERVER_PRINCIPAL = ConfigurationManager.AppSettings.Get("URL_SERVER");
        public readonly static string SERVER_BIO_FACIAL = ConfigurationManager.AppSettings.Get("SERVICE_BIO");
        public readonly static string SERVER_SMS = ConfigurationManager.AppSettings.Get("SERVICE_SMS");
        public readonly static string SERVER_GENERAL_SERVICE = ConfigurationManager.AppSettings.Get("SERVICE_GENERAL");
        public readonly static string SERVER_GESTION_CANALES = ConfigurationManager.AppSettings.Get("SERVER_GESTION_CANALES");
        public readonly static string URL_CONSULTA_RENIEC = ConfigurationManager.AppSettings.Get("URL_RENIEC");

        /************** SERVICIOS -  DOCUMENTOS DIGITALES *************/
        public readonly static string URL_GUARDAR_INTENTO = SERVER_PRINCIPAL + "/Documentos/guardarIntento";
        public readonly static string URL_OBTENER_CREDITO = SERVER_PRINCIPAL + "/Documentos/obtenercredito";
        public readonly static string URL_GET_DATOS_CREDITO = SERVER_PRINCIPAL + "/Documentos/getDatosCredito";
        public readonly static string URL_OBTENER_CRONOGRAMA = SERVER_PRINCIPAL + "/Documentos/obtenercronograma";
        public readonly static string URL_LISTAR_COMBINCACIONES_AUTDSCTO = SERVER_PRINCIPAL + "/Documentos/listarCombinacionesAutoDescuento";
        public readonly static string URL_OBTENER_SOLICITUD = SERVER_PRINCIPAL + "/Documentos/obtenersolicitud";
        public readonly static string URL_OBTENER_PARAMETRO = SERVER_PRINCIPAL + "/Documentos/obtener_cre_par_gen_sis";
        public readonly static string URL_PROCESAR_DIGITAL = SERVER_PRINCIPAL + "/Documentos/procesardocumentodigital";
        public readonly static string URL_ACTUALIZAR_DOCUMENTOS_DIGITALES = SERVER_PRINCIPAL + "/Documentos/actualizardocumentodigital";
        public readonly static string URL_OBTENER_ARCHIVOS_ADJUNTOS = SERVER_PRINCIPAL + "/Documentos/getImagenes";
        public readonly static string URL_OBTENER_SOLICITUD_DOC_PDF = SERVER_PRINCIPAL + "/Documentos/getSolicitudDocPdf";
        public readonly static string URL_OBTENER_PAGOS_ABONO = SERVER_PRINCIPAL + "/Documentos/obtenerpagosabono";
        public readonly static string URL_OBTENER_CUOTAS_COBRANZA = SERVER_PRINCIPAL + "/Documentos/cuotasencobranza";
        public readonly static string URL_ACTUALIZAR_DOCUMENTOS_REQUISITOS = SERVER_PRINCIPAL + "/Documentos/actualizaDocumentosRequisito";
        public readonly static string URL_OBTENER_DOCUMENTOS_CREDITO_TIPO = SERVER_PRINCIPAL + "/Documentos/ObtenerArchivoPorDocumento";
        public readonly static string URL_ENVIAR_MENSAJE = SERVER_PRINCIPAL + "/Documentos/mensajetasapromocional";
        public readonly static string URL_GRABAR_CONTROL_ERROR = SERVER_PRINCIPAL + "/error/save";
        public readonly static string URL_LISTAR_DOCUMENTOS_CREDITO_IMPRESION = SERVER_PRINCIPAL + "/Documentos/listarDocumentosCreditosImpresion";
        public readonly static string URL_DESCARGAR_ESTADO_CUENTA = SERVER_PRINCIPAL + "/Documentos/obtenerestadocuenta";
        public readonly static string URL_UPLOAD_SUSTENTO_COMPRA_DEUDA = SERVER_PRINCIPAL + "/Documentos/SustentoCompraDeuda";
        public readonly static string URL_DOWNLOAD_SUSTENTO_COMPRA_DEUDA = SERVER_PRINCIPAL + "/Documentos/ObtenerSustentoCompraDeuda";

        public readonly static string URL_OBTENER_TOKEN = SERVER_PRINCIPAL + "/Token/obtenerToken";
        public readonly static string URL_TOKEN_OBTENER_ASOCIADO = SERVER_PRINCIPAL + "/Token/obtenerAsociado";
        public readonly static string URL_OBTENER_URL_SERVICE = SERVER_PRINCIPAL + "/Token/obtenerUrlService";

        public readonly static string URL_OBTENER_COMPRA_DEUDA = SERVER_PRINCIPAL + "/Documentos/obtenerDatosCompraDeuda";
        public readonly static string URL_OBTENER_SOLICITUD_BENEFICIO = SERVER_PRINCIPAL + "/SolicitudBeneficio/ObtenerSolicitud";
        public readonly static string URL_LISTAR_ARCHIVOS_SOLICITUD_BENEFICIO = SERVER_PRINCIPAL + "/SolicitudBeneficio/ListarArchivosSolicitud";
        public readonly static string URL_OBTENER_FILE_SOLICITUD_BENEFICIO = SERVER_PRINCIPAL + "/SolicitudBeneficio/ObtenerFileSolicitud";
        public readonly static string URL_UPLOAD_FACIAL_SOLICITUD_BENEFICIO = SERVER_PRINCIPAL + "/SolicitudBeneficio/UploadSolicitudFacial";
        public readonly static string URL_UPDATE_SOLICITUD_BENEFICIO_DOCUMENTO = SERVER_PRINCIPAL + "/SolicitudBeneficio/UpdateSolicitudDocumento";
        public readonly static string URL_GUARDAR_INTENTO_SOLICITUD_BENEFICIO = SERVER_PRINCIPAL + "/SolicitudBeneficio/GrabarIntentoSolicitudBeneficio";
        public readonly static string URL_GRABAR_INTENTO_CARTA_BENEFICIARIOS = SERVER_PRINCIPAL + "/CartaBeneficiarios/GrabarIntentoCartaBeneficiarios";
        public readonly static string URL_OBTENER_CARTA_BENEFICIARIO = SERVER_PRINCIPAL + "/CartaBeneficiarios/getCartaBenCabecera";
        public readonly static string URL_OBTENER_BENEFICIARIOS_CARTA_BEN = SERVER_PRINCIPAL + "/CartaBeneficiarios/getBeneficiarios";
        public readonly static string URL_ACTUALIZAR_DOCUMENTO_CARTA_BEN = SERVER_PRINCIPAL + "/CartaBeneficiarios/actSolCartaBenxFirmaElec_Regular";            

        public readonly static string URL_GET_EECC_DETALLE_CAB = SERVER_PRINCIPAL + "/Documentos/get_EECC_detalle_cab";
        public readonly static string URL_GET_EECC_DETALLE_DET = SERVER_PRINCIPAL + "/Documentos/get_EECC_detalle_det";

        public readonly static string URL_OBTENER_ARCHIVO_DOCU_BENEFICIOS = SERVER_PRINCIPAL + "/SolicitudBeneficio/ObtenerArchivoDocuBeneficios";
        public readonly static string URL_OBTENER_ARCHIVO_DOCU_TRAMITES = SERVER_PRINCIPAL + "/SolicitudBeneficio/ObtenerArchivoDocuTramites";
        public readonly static string LISTA_TIPO_DOCUMENTOS_TRAMITE = SERVER_PRINCIPAL + "/SolicitudBeneficio/listatipoDocumentosTramite";

        public readonly static string URL_TIPO_DOCUMENTO_SOLICITUD_BENEFICIO = SERVER_PRINCIPAL + "/SolicitudBeneficio/ListarTipoDocumento";
        public readonly static string URL_GRABA_DOCUMENTOS_TRAMITE = SERVER_PRINCIPAL + "/SolicitudBeneficio/grabaDocuTramites";
        public readonly static string URL_LISTAR_DOCUMENTOS_CREDITO = SERVER_PRINCIPAL + "/Documentos/listarDocumentosCreditos";
        public readonly static string URL_OBTENERCREDITO = SERVER_PRINCIPAL + "/Documentos/obtenercredito";
        public readonly static string URL_GETDATOSTOKENDET = SERVER_PRINCIPAL + "/Afiliacion/ObtenerDatosTokenDet";
        public readonly static string URL_VALIDADOCU_CRE = SERVER_PRINCIPAL + "/Documentos/validaDocuCre";
        public readonly static string URL_VALIDA_CARTABEN_BIOFACIAL = SERVER_PRINCIPAL + "/CartaBeneficiarios/validaDocuCartaBenBioFacial";
        public readonly static string URL_DESCARGAR_INFORME_DESEMBOLSO = SERVER_PRINCIPAL + "/cuenta/GetInformeDesembolso";

        /************** SERVICIOS - RENIEC *************/
        public readonly static string URL_OBTENER_FOTO = SERVER_BIO_FACIAL + "/Reniec/ObtenerFotoReniec";
        public readonly static string URL_OBTENER_RECONOCIMIENTO_FACIAL = SERVER_BIO_FACIAL + "/Reniec/obtenerreconocimiento";
        public readonly static string URL_VERIFICAR_FACIAL = SERVER_BIO_FACIAL + "/Reniec/VerificarIdentidadFacial";

        /************** SERVICIOS - GENERAL *************/
        public readonly static string URL_OBTENER_ASOCIADO = SERVER_GENERAL_SERVICE + "/Asociado/obtenerdatos";
        public readonly static string URL_OBTENER_PARAMETRO_GENERAL = SERVER_GENERAL_SERVICE + "/General/getParametros";
        public readonly static string URL_ENVIO_CORREO_CRE_LOG = SERVER_GENERAL_SERVICE + "/ProcesoLog/registrarLog";
        /************** SERVICIO CUENTA INDIVIDUAL ******/
        public readonly static string URL_DESCARGAR_CUENTA_INVIDUAL = SERVER_PRINCIPAL + "/cuenta/getctaindividual";
        public readonly static string URL_DESCARGAR_CUENTA_INVIDUAL_LOTE = SERVER_PRINCIPAL + "/cuenta/getctaindividualLote";
        public readonly static string URL_DESCARGAR_CUENTA_INVIDUAL_MASIVO = SERVER_PRINCIPAL + "/cuenta/getctaindividualMasivo";
        public readonly static string URL_ENVIAR_CUENTA_INVIDUAL = SERVER_PRINCIPAL + "/cuenta/enviarctaindividualEncrypt";
        public readonly static string URL_DESCARGAR_DET_APORTES_NOPAGADOS = SERVER_PRINCIPAL + "/cuenta/getDetalleAportesNoPagados";
        public readonly static string URL_DESCARGAR_CUENTA_INVIDUAL_DATA = SERVER_PRINCIPAL + "/cuenta/getctaindividualData";        
        /************** SERVICIO GESTION DE CANALES ******/
        public readonly static string URL_OBTENER_CALIFICACON_SOL_BENE = SERVER_GESTION_CANALES + "/Beneficios/GetCalificacionSolitudBene";
        public readonly static string URL_OBTENER_SOLICITUD_BENE = SERVER_GESTION_CANALES + "/Beneficios/GetSolicitudBene";
        public readonly static string URL_OBTENER_INDICADORES_CALIFICACION = SERVER_GESTION_CANALES + "/Beneficios/getSolicitudPresencialIndicadoresCalificacion";
        public readonly static string URL_UPDATE_CALIFICACION_SOLICITUD_DOCUMENTO = SERVER_PRINCIPAL + "/SolicitudBeneficio/UpdateSolicitudDocumento";


        public readonly static string URL_ENVIAR_CORREO_AFILICACION_REGULARIZAR = SERVER_PRINCIPAL + "/Token/EnviarTokenCorreoAfiliacionesRegularizar";
        public readonly static string URL_ENVIAR_CORREO_INTERES_AFILICACION = SERVER_PRINCIPAL + "/Token/EnviarTokenCorreoInteresAfiliacion";
        public readonly static string URL_ENVIAR_CORREO_MENSAJE_FACIAL = SERVER_PRINCIPAL + "/Documento/EnviarCorreoMensajeFacial";
        public readonly static string URL_ENVIAR_CORREO_CINCO_INTENTOS_FALLIDOS = SERVER_PRINCIPAL + "/CartaBeneficiarios/EnviarCorreoCincoIntentosFallidos";
        public readonly static string URL_LISTAR_AGENDAMIENTO_COMPRA_DEUDA = SERVER_PRINCIPAL + "/Documentos/listarAgendamientoCompraDeuda";
        public readonly static string URL_OBTENERESTADOLPDPXUNIDAD = SERVER_PRINCIPAL + "/Documentos/obtenerEstadoLpdpxUnidad";

        /************ CRÉDITOS - LISTA DE AUTORIZACIÓN DE RECOJO DE CHEQUES ***********************/
        public readonly static string URL_AUTORIZACION_RECOJO_CHEQUES = SERVER_PRINCIPAL + "/Documentos/listarAutorizacionRecojoCheques";

        /************************************ REPORTES PREVISIÓN ********************************/
        public readonly static string URL_REP_RESUMEN_FSC = SERVER_PRINCIPAL + "/Prevision/obtenerReporteResumenFSC";
        public readonly static string URL_REP_DETALLE_FSC = SERVER_PRINCIPAL + "/Prevision/obtenerReporteDetalleFSC";
        public readonly static string URL_REP_CARGOS_ABONOS = SERVER_PRINCIPAL + "/Prevision/obtenerReporteCargosyAbonos";
        public readonly static string URL_REP_ACEPTACION_EXP = SERVER_PRINCIPAL + "/Prevision/obtenerReporteAceptacionExpediente";
        public readonly static string URL_REP_CRONOGRAMA_PAGOS = SERVER_PRINCIPAL + "/Prevision/obtenerReporteCronogramaPagos";
        public readonly static string URL_REP_CRONOGRAMA_DETALLE = SERVER_PRINCIPAL + "/Prevision/obtenerReporteCronogramaDetalle";
        public readonly static string URL_REP_VALIDACION_EXP = SERVER_PRINCIPAL + "/Prevision/obtenerReporteValidacionExpediente";
        public readonly static string URL_REP_TIPOS_DOCUMENTOS_PREVISION = SERVER_PRINCIPAL + "/Prevision/obtenerTiposDocumentosPrevision";
        public readonly static string URL_REP_LIQUI_BENEFI_PREVISION = SERVER_PRINCIPAL + "/Prevision/obtenerReporteHojaLiquidacionBeneficio";
        public readonly static string URL_REP_RESUMEN_CTAIND = SERVER_PRINCIPAL + "/Cuenta/getctaindividualData";
        public readonly static string URL_REP_CTAIND_X_DOCENTE = SERVER_PRINCIPAL + "/Cuenta/getCuentaIndividualxDocente";




        public readonly static string URL_BUSCAR_RENIEC = URL_CONSULTA_RENIEC + "/reniec/buscarenReniec";

        public readonly static string URL_DOCUMENTO_PREVISION_PREVIEW = SERVER_PRINCIPAL + "/Prevision/obtenerReportePreview";


        public readonly static string[] excludedParams = {
                "ALL_HTTP",
                "ALL_RAW",
                "APPL_MD_PATH",
                "APPL_PHYSICAL_PATH",
                "AUTH_TYPE",
                "AUTH_USER",
                "AUTH_PASSWORD",
                "LOGON_USER",
                "REMOTE_USER",
                "CERT_COOKIE",
                "CERT_FLAGS",
                "CERT_ISSUER",
                "CERT_KEYSIZE",
                "CERT_SECRETKEYSIZE",
                "CERT_SERIALNUMBER",
                "CERT_SERVER_ISSUER",
                "CERT_SERVER_SUBJECT",
                "CERT_SUBJECT",
                "GATEWAY_INTERFACE",
                "HTTPS_KEYSIZE",
                "HTTPS_SECRETKEYSIZE",
                "HTTPS_SERVER_ISSUER",
                "HTTPS_SERVER_SUBJECT",
                "INSTANCE_ID",
                "INSTANCE_META_PATH",
                "PATH_TRANSLATED",
                "SERVER_PORT_SECURE",
                "HTTP_CONNECTION",
                "HTTP_CONTENT_LENGTH",
                "HTTP_ACCEPT_ENCODING",
                "HTTP_ACCEPT_LANGUAGE",
                "HTTP_SEC_CH_UA",
                "HTTP_SEC_CH_UA_MOBILE",
                "HTTP_SEC_FETCH_SITE",
                "HTTP_SEC_FETCH_MODE",
                "HTTP_SEC_FETCH_DEST",
                "HTTP_ACCEPT",
                "SCRIPT_NAME",
                "SERVER_SOFTWARE",
                "PATH_INFO",
                "HTTP_CONTENT_TYPE",
                "SERVER_PORT",
                "SERVER_NAME",
                "SERVER_PROTOCOL",
                "REMOTE_HOST",
                "LOCAL_ADDR",
                "HTTP_CACHE_CONTROL",
                "HTTP_UPGRADE_INSECURE_REQUESTS",
                "HTTP_SEC_FETCH_USER",
                "HTTP_EXPECT"
            };

        public static string GetHostName()
        {
            return Dns.GetHostName();
        }

        public static string IP()
        {
            IPAddress[] ipaddress = Dns.GetHostAddresses(Dns.GetHostName());
            foreach (IPAddress ip in ipaddress)
            {
                if (ip.AddressFamily.ToString() == "InterNetwork")
                {
                    return ip.ToString();
                }
            }
            return null;
        }
        public static string GetValue(string value)
        {
            if (value != null && value.Trim().Length > 4000)
            {
                return value.Trim().Substring(0, 4000);
            }
            return value;
        }
        public static string GetClientIpAddress()
        {
            try
            {
                System.Web.HttpContext context = System.Web.HttpContext.Current;
                string ipAddress = context.Request.ServerVariables["HTTP_X_FORWARDED_FOR"];

                if (!string.IsNullOrEmpty(ipAddress))
                {
                    string[] addresses = ipAddress.Split(',');
                    if (addresses.Length != 0)
                    {
                        return addresses[0];
                    }
                }

                return context.Request.ServerVariables["REMOTE_ADDR"];
            }
            catch (Exception ex)
            {
                return null;
            }
        }
    }
}