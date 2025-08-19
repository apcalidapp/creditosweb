using System;
using System.Collections.Generic;
using System.Configuration;
using System.Linq;
using System.Net;
using System.Web;

namespace FirmaElectronicaService.Models
{
    public class Constantes
    {
        public const string CODAPLI = "013";
        public const string NOMBRE_APLICACION = "FirmaElectronicaService";
        public const string OCURRIDO_PROBLEMA_SERVIDOR = "HA OCURRIDO UN PROBLEMA CON EL SERVIDOR";
        public const string SP_SIO_CONTROL_ERROR_INS = "DB2ADMIN.SP_SIO_CONTROL_ERROR_INS";
        public const string DB_001 = "001";
        public const string DB_002 = "002";
        public const string DB_003 = "003";
        public const string DB_004 = "004";
        public const string DB_006 = "006";
        public static string DB_CONEXION = ConfigurationManager.AppSettings.Get("CONEXION");
        public static string DB_KEY = "71638B54F51FFEF2A0C2DDB10E213A2D";
        public const string SP_SIO_WEB_CONFIG_SEL = "SIOSEG.SP_SIO_WEB_CONFIG_SEL";


        public const string SP_SFE_GET_TOKEN = "DB2ADMIN.SP_SFE_GET_TOKEN";
        public const string SP_SFE_GET_URLSERVICE = "DB2ADMIN.SP_SFE_GET_URLSERVICE";
        public const string SP_SFE_GET_ASOCIADO = "DB2ADMIN.SP_SFE_GET_ASOCIADO";
        public const string SP_SFE_VALIDA_TOKEN = "DB2ADMIN.SP_SFE_VALIDA_TOKEN";
        public const string SP_SFE_GET_NRO_PET_TOKEN = "DB2ADMIN.SP_SFE_GET_NRO_PET_TOKEN";
        public const string SP_SFE_GET_DATOSTOKEN = "DB2ADMIN.SP_SFE_GET_DATOSTOKEN";
        public const string SP_SFE_AUDITORIA = "DB2ADMIN.SP_SFE_AUDITORIA";
        public const string SP_SFE_GET_INTENTOS = "DB2ADMIN.SP_SFE_GET_INTENTOS";
        public const string SP_SFE_VALIDA_FIRMA = "DB2ADMIN.SP_SFE_VALIDA_FIRMA";
        public const string SP_SFE_GRABAR_FIRMA = "DB2ADMIN.SP_SFE_GRABAR_FIRMA";
        public const string SP_SFE_GET_DOCUMENTOS = "DB2ADMIN.SP_SFE_GET_DOCUMENTOS";
        public const string SP_SFE_GET_TOKEN_DET = "DB2ADMIN.SP_SFE_GET_TOKEN_DET";
        public const string SP_SFE_GET_TOKEN_ESTADO = "DB2ADMIN.SP_SFE_GET_TOKEN_ESTADO";
        public const string SP_SFE_GET_DATOS_CREDITO = "DB2ADMIN.SP_SFE_GET_DATOS_CREDITO";
        public const string SP_SFE_GRABAR_CONTROL = "DB2ADMIN.SP_SFE_GRABAR_CONTROL";

        public const string SP_APO201_AFILIACION_SEL = "DB2ADMIN.SP_APO201_AFILIACION_SEL";
        public const string SP_GET_TOKEN_INTENTOS = "DB2ADMIN.SP_GET_TOKEN_INTENTOS";
        public const string SP_SFE_TOKEN_UPD = "DB2ADMIN.SP_SFE_TOKEN_UPD";

        public const string SP_SFE_TOKEN_FINAL_UPD = "DB2ADMIN.SP_SFE_TOKEN_FINAL_UPD";
        public const string SP_SFE_GET_VALIDDOCU = "DB2ADMIN.SP_SFE_GET_VALIDDOCU";

        public const string SP_AFI_RENIEC_CAP_SEL = "DB2ADMIN.SP_AFI_RENIEC_CAP_SEL";
        public const string SP_AFI_TOKEN_RECHAZO_INS = "DB2ADMIN.SP_AFI_TOKEN_RECHAZO_INS";

        public const string SP_PRE_SOL_WEB_GET_DOCS = "DB2ADMIN.SP_PRE_SOL_WEB_GET_DOCS";
        public const string SP_SFE_GET_CODGES_TOKEN = "DB2ADMIN.SP_SFE_GET_CODGES_TOKEN";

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