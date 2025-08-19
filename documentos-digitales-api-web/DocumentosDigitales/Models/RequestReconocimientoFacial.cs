using System;
using System.Collections.Generic;
using System.Linq;
using System.Security.Cryptography;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class RequestReconocimientoFacial
    {
        /// <summary>
        /// Código de opción
        /// 1 = RECONOCIMIENTO FACIAL DESDE EL SISTEMA DE CREDITOS
        /// 2 = RECONOCIMIENTO FACIAL DESDE LINK - REGULARIZACION DE DOCUMENTOS
        /// 3 = RECONOCIMIENTO FACIAL DESDE LA WEB/APP
        /// </summary>
        public decimal OPCION { set; get; }
        /// <summary>
        /// Código de asociado
        /// </summary>
        public string ASOID { set; get; }
        /// <summary>
        /// Número de crédito
        /// </summary>
        public string CREDID { set; get; }
        /// <summary>
        /// Usuario de registro
        /// </summary>
        public string USUREG { set; get; }
        /// <summary>
        /// Captura facial (imagen) en base64
        /// </summary>
        public string capturaFacial { set; get; }
        /// <summary>
        /// Cortar imagen
        /// </summary>
        public bool CORTAR { set; get; }
        /// <summary>
        /// Recoger documento
        /// V = VIRTUAL
        /// O = OFICINA
        /// F = FACIAL
        /// </summary>
        public string RECOGERDOC { set; get; }
        /// <summary>
        /// Código de aplicación
        /// </summary>
        public string CODAPLI{ set; get; }
        /// <summary>
        /// Proceso
        /// 1 = individual
        /// 2 = masivo
        /// </summary>
        public decimal? PROCESO { set; get; }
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
        public decimal? TOKEN { set; get; }
        
    }
}