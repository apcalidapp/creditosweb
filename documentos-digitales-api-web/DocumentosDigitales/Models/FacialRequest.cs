using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class FacialRequest
    {
        public string nuDni { set; get; }
        public string capturaFacial { set; get; }
        public string USUREG { set; get; }
        public string CODAPLI { set; get; }
        public string aplicacion { set; get; }
        public bool CORTAR { set; get; }
        public decimal? PROCESO { set; get; }
        /// <summary>
        /// Código de área que carga el comsumo
        /// </summary>
        public decimal? CODARECARCONS { set; get; }
        /// <summary>
        /// Código de opción del sistema
        /// </summary>
        public string CODOPCION { set; get; }
        public string UA { set; get; }
        public string DISPOSITIVO { set; get; }
        public string MOBILE { set; get; }
        public string PHONE { set; get; }
        public string TABLET { set; get; }
        public string OS { set; get; }
        public string USERAGENT { set; get; }
        public string LATITUDE { set; get; }
        public string LONGITUDE { set; get; }

        public string mensajeInfo { set; get; }
    }
}