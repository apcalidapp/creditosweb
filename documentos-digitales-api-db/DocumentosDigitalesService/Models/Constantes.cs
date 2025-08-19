using System;
using System.Collections.Generic;
using System.Configuration;
using System.Linq;
using System.Net;
using System.Web;

namespace DocumentosDigitalesService.Models
{
    public class Constantes
    {
        public const string OCURRIDO_PROBLEMA_SERVIDOR = "HA OCURRIDO UN PROBLEMA CON EL SERVIDOR";
        public const string CODAPLI = "019";
        public const string NOMBRE_APLICACION = "DocumentosDigitalesService";

        public const string SP_SIO_CONTROL_ERROR_INS = "DB2ADMIN.SP_SIO_CONTROL_ERROR_INS";
        public const string SP_CRE_SOL_WEB_SEL_IMG = "DB2ADMIN.SP_CRE_SOL_WEB_SEL_IMG";
        public const string SP_CRE301_DOCUMENTO_SEL_BLOB = "DB2ADMIN.SP_CRE301_DOCUMENTO_SEL_BLOB";
        public const string SP_CRE301_TASA_PROM = "DB2ADMIN.SP_CRE301_TASA_PROM";
        public const string SP_CRE301_SEL = "DB2ADMIN.PCK_CRE_OTORGAMIENTO_CREDITO.SP_CRE301_SEL";
        public const string SP_CRE302_SEL = "DB2ADMIN.PCK_CRE_OTORGAMIENTO_CREDITO.SP_CRE302_SEL";
        public const string SP_CRE310_SEL = "DB2ADMIN.PCK_CRE_OTORGAMIENTO_CREDITO.SP_CRE310_SEL";
        public const string SP_CRE302_SEL_14 = "DB2ADMIN.PCK_CRE_OTORGAMIENTO_CREDITO.SP_CRE302_SEL_14"; 
        public const string SP_SOLICITUD_SEL = "DB2ADMIN.PCK_CRE_OTORGAMIENTO_CREDITO.SP_SOLICITUD_SEL";
        public const string SP_APO201_SEL = "DB2ADMIN.SP_APO201_SEL";
        public const string SP_CRE_PAR_GEN_SIS_SEL = "DB2ADMIN.SP_CRE_PAR_GEN_SIS_SEL";
        public const string SP_CRE301_NROINTENTO_INS = "DB2ADMIN.SP_CRE301_NROINTENTO_INS";
        public const string SP_CRE301_DOCUMENTO_SIS_UPD = "DB2ADMIN.SP_CRE301_DOCUMENTO_SIS_UPD";
        public const string SP_CRE301_DOCUMENTO_SIS_INS = "DB2ADMIN.SP_CRE301_DOCUMENTO_SIS_INS";
        public const string SP_CRE301_DOCUMENTO_SIS_REM = "DB2ADMIN.SP_CRE301_DOCUMENTO_SIS_REM"; 

        public const string SP_SFE_GET_TOKEN = "DB2ADMIN.SP_SFE_GET_TOKEN";
        public const string SP_SFE_GET_URLSERVICE = "DB2ADMIN.SP_SFE_GET_URLSERVICE";
        public const string SP_SFE_GET_ASOCIADO = "DB2ADMIN.SP_SFE_GET_ASOCIADO";

        public const string SP_CRE_DOC_REQ_EVAL_INS = "DB2ADMIN.SP_CRE_DOC_REQ_EVAL_INS";
        public const string SP_CRE_DOC_REQ_EVAL_PDF_SEL = "DB2ADMIN.SP_CRE_DOC_REQ_EVAL_PDF_SEL";

        public const string SP_SFE_GET_DATOSTOKEN = "DB2ADMIN.SP_SFE_GET_DATOSTOKEN";
        public const string SP_PRE_SOL_WEB_INS = "DB2ADMIN.SP_PRE_SOL_WEB_INS";
        public const string SP_PRE_SOL_WEB_DOC_INS = "DB2ADMIN.SP_PRE_SOL_WEB_DOC_INS";
        public const string SP_PRE_GES_GET_EECCDET_CAB = "DB2ADMIN.SP_PRE_GES_GET_EECCDET_CAB";
        public const string SP_PRE_GES_GET_EECCDET_DET = "DB2ADMIN.SP_PRE_GES_GET_EECCDET_DET";

        public const string SP_TOKEN_BIONROINTENTO_UPD = "DB2ADMIN.SP_TOKEN_BIONROINTENTO_UPD";
        public const string SP_CRE301_IMPRIME_DOC_SEL = "DB2ADMIN.SP_CRE301_IMPRIME_DOC_SEL";
        public const string SP_CRE301_ESTADO_CUENTA = "DB2ADMIN.PCK_CRE_OTORGAMIENTO_CREDITO.SP_CRE301_ESTADO_CUENTA";
        
        public const string SP_SIO_COMPRA_DEUDA_DET_ARCH = "DB2ADMIN.SP_SIO_COMPRA_DEUDA_DET_ARCH";
        public const string SP_SIO_COMPRA_DEUDA_SEL_BLOB = "DB2ADMIN.SP_SIO_COMPRA_DEUDA_SEL_BLOB";        
        public const string SP_COMPRA_DEUDA_SEL = "DB2ADMIN.PCK_CRE_OTORGAMIENTO_CREDITO.SP_COMPRA_DEUDA_SEL";

        public const string SP_PRE_GET_REG_AUDIO = "SIOPRE.SP_PRE_GET_REG_AUDIO";
        public const string SP_SIO_SOL_BENEF_CAB_BIO_UPD = "SIOPRE.SP_SIO_SOL_BENEF_CAB_BIO_UPD";
        public const string SP_SIO_SOL_BENEFICIO_ADJ_INS = "SIOPRE.SP_SIO_SOL_BENEFICIO_ADJ_INS";
        public const string SP_SIO_SOLICITUD_BENEFICIO_GET = "SIOPRE.SP_SIO_SOLICITUD_BENEFICIO_GET"; 
        public const string SP_SIO_SOL_BENEFICIO_ADJ_SEL = "SIOPRE.SP_SIO_SOL_BENEFICIO_ADJ_SEL";
        public const string SP_SOL_DOCU_TRAMITES_SEL = "SIOPRE.SP_SOL_DOCU_TRAMITES_SEL";
        public const string SP_SIO_BEN_TIPO_DOCUMENTO_SEL = "SIOPRE.SP_SIO_BEN_TIPO_DOCUMENTO_SEL";
        public const string SP_SIO_SOL_BENEFICIO_ADJ_FILE = "SIOPRE.SP_SIO_SOL_BENEFICIO_ADJ_FILE";
        public const string SP_SIO_SOL_BENEFICIO_CAB_INT = "SIOPRE.SP_SIO_SOL_BENEFICIO_CAB_INT";
        public const string SP_SIO_SOL_BEN_SEL_BLOB = "SIOPRE.SP_SIO_SOL_BEN_SEL_BLOB";
        public const string SP_SIO_SOL_TRA_SEL_BLOB = "SIOPRE.SP_SIO_SOL_TRA_SEL_BLOB";
        public const string SP_SIO_CAR_BENEFICIO_CAB_INT = "DB2ADMIN.SP_SIO_CAR_BENEFICIO_CAB_INT";
        public const string SP_PRE_CARTABEN_BENE_GET = "DB2ADMIN.SP_PRE_CARTABEN_BENE_GET";
        public const string SP_PRE_CARTABEN_CAB_GET = "DB2ADMIN.SP_PRE_CARTABEN_CAB_GET";
        public const string SP_PRE_CARTABEN_ARCH_INS = "DB2ADMIN.SP_PRE_CARTABEN_ARCH_INS";
        public const string SP_PRE_CARTABEN_WEB_UPD = "DB2ADMIN.SP_PRE_CARTABEN_WEB_UPD";
        public const string SP_SIOP_GET_ASO_CRE = "DB2ADMIN.SP_SIOP_GET_ASO_CRE";
        public const string SP_CRE301_DOC_SEL = "DB2ADMIN.SP_CRE301_DOC_SEL";
        public const string SP_ASO_SOL_AFILI_VAL_BIO = "DB2ADMIN.SP_ASO_SOL_AFILI_VAL_BIO";
        public const string SP_SFE_GET_VALIDDOCU = "DB2ADMIN.SP_SFE_GET_VALIDDOCU";
        public const string SP_SFE_GET_VALID_CARTABEN = "DB2ADMIN.SP_SFE_GET_VALID_CARTABEN";

        public const string DB_001 = "001";
        public const string DB_005 = "005";
        public const string DB_006 = "006";
        public const string DB_015 = "015";
        public static string DB_CONEXION = ConfigurationManager.AppSettings.Get("CONEXION");
        public static string DB_KEY = "71638B54F51FFEF2A0C2DDB10E213A2D";
        public const string SP_SIO_WEB_CONFIG_SEL = "SIOSEG.SP_SIO_WEB_CONFIG_SEL";

        public const string SP_ASO_SOL_AFILI_SEL_INTENTOS = "DB2ADMIN.SP_ASO_SOL_AFILI_SEL_INTENTOS";
        public const string SP_ASO_AFILI_UPD_INTENTO = "DB2ADMIN.SP_ASO_AFILI_UPD_INTENTO";
        public const string SP_APO201_AFILIACION_SEL = "DB2ADMIN.SP_APO201_AFILIACION_SEL";
        public const string SP_ASO_SOL_AFILI_DOC_BIO_UPD = "DB2ADMIN.SP_ASO_SOL_AFILI_DOC_BIO_UPD";
        public const string SP_SIO_LPDP_GET_ESTADOXUNIDAD = "DB2ADMIN.SP_SIO_LPDP_GET_ESTADOXUNIDAD";
        public const string SP_PRE_CARGOSYABONOS_SEL = "SIOPRE.SP_PRE_CARGOSYABONOS_SEL";
        public const string SP_SIO_ACEPTA_EXPEDIENTE_SEL = "SIOPRE.SP_SIO_ACEPTA_EXPEDIENTE_SEL";

        //CUENTA INDIVIDUAL
        public const string SP_CRE_CTA_IND = "DB2ADMIN.PCK_CRE_CTA_IND.SP_CRE_CTA_IND";
        public const string SP_CUENTAIND_CONFIG_GET = "DB2ADMIN.SP_CUENTAIND_CONFIG_GET";

        //CUENTRA INDIVIDUAL MASIVO
        public const string SP_CUENTA_INDIVIDUAL_MASIVO = "SIOCTA.SP_CUENTA_INDIVIDUAL_MASIVO";

        public const string SP_CRE_COMDEU_AGENDAMIENTO = "DB2ADMIN.SP_CRE_COMDEU_AGENDAMIENTO";

        //INFORME DESEMBOLSO OFICIOS
        public const string SP_SEL_CRE_INFO_DESEM_CAB = "DB2ADMIN.SP_SEL_CRE_INFO_DESEM_CAB";
        public const string SP_SEL_CRE_INFO_DESEM_DET = "DB2ADMIN.SP_SEL_CRE_INFO_DESEM_DET";

        //LISTA DE AUTORIZACIÓN DE RECOJO DE CHEQUES
        public const string SP_SEL_CRE_AUTO_REC_CHQ = "SIOCRE.SP_AUTORECOJOCHEQUE_SEL";
        public const string SP_CRE301_LIST_AUTDSCTO = "SIOCRE.SP_CRE301_LIST_AUTDSCTO";
        //PREVISION - REPORTE DE FSC
        public const string SP_PRE_REP_EXPRESFONSOL = "SIOPRE.SP_PRE_REP_EXPRESFONSOL";
        public const string SP_PRE_REP_EXPDETFONSOL = "SIOPRE.SP_PRE_REP_EXPDETFONSOL";

        public const string SP_SIO_CRONOGRAMA_CABECERA = "SIOPRE.SP_SIO_CRONOGRAMA_CABECERA";
        public const string SP_SIO_CRONOGRAMA_DETALLE = "SIOPRE.SP_SIO_CRONOGRAMA_DETALLE";
        public const string SP_PRE_VAL_LIQUI_SEL = "SIOPRE.SP_PRE_VAL_LIQUI_SEL";
        public const string SP_PRE_LIQUIDACION_SEL = "SIOPRE.SP_PRE_LIQUIDACION_SEL";
        public const string SP_PRE_GET_TIPO_DOCUMENTOS = "SIOPRE.SP_PRE_GET_TIPO_DOCUMENTOS";
        

        public static string[] excludedParams = {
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
            catch (Exception)
            {
                return null;
            }
        }
    }

}