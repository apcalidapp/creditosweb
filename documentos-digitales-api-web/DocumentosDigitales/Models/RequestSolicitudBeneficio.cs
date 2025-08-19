using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class RequestSolicitudBeneficio
    {
        /// <summary>
        /// DNI del asociado
        /// </summary>
        public string nuDNI { set; get; }
        /// <summary>
        /// Código de solicitud
        /// </summary>
        public decimal CODSOL { set; get; }
        /// <summary>
        /// Imagen en base64
        /// </summary>
        public string capturaFacial { set; get; }
        /// <summary>
        /// Cortar la imagen
        /// true = corta
        /// false = no corta
        /// </summary>
        public bool CORTAR { set; get; }
        /// <summary>
        /// Usuario de registro
        /// </summary>
        public string USUREG { set; get; }
        /// <summary>
        /// Código de aplicación
        /// </summary>
        public string CODAPLI { set; get; }
        /// <summary>
        /// Proceso
        /// 1 = individual
        /// 2 = masivo
        /// </summary>
        public decimal? PROCESO { set; get; }

        public string mensajeInfo { set; get; }
        /// <summary>
        /// Código de opción del sistema
        /// </summary>
        public string CODOPCION { set; get; }
        /// <summary>
        /// Código de área que se carga el comsumo
        /// </summary>
        public decimal? CODARECARCONS { set; get; }
        /// <summary>
        /// User-Agent 
        /// </summary>
        public string UA { set; get; }
        /// <summary>
        /// Dispositivo
        /// </summary>
        public string DISPOSITIVO { set; get; }
        public string MOBILE { set; get; }
        public string PHONE { set; get; }
        public string TABLET { set; get; }
        /// <summary>
        /// Sistema operativo
        /// </summary>
        public string OS { set; get; }
        /// <summary>
        /// Browser o navegador
        /// </summary>
        public string USERAGENT { set; get; }
        /// <summary>
        /// Ubicación latitud
        /// </summary>
        public string LATITUDE { set; get; }
        /// <summary>
        /// Ubicación longitud
        /// </summary>
        public string LONGITUDE { set; get; }
        public string AUTDATOS { set; get; }

        public byte[] FILEBYTES { set; get; }

        public string FLG_OBS { set; get; }

    }

}