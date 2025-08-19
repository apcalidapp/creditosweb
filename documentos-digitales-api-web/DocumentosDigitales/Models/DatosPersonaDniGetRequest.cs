using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class DatosPersonaDniGetRequest
    {
        public string ASODNI { get; set; }
        public string CODAPLI { get; set; }
        public decimal PROCESO { get; set; }
        public decimal CODARECARCONS { get; set; }
        public bool IRRENIEC { get; set; }
        public string CODOPCION { get; set; }
        public string USUREG { get; set; }
        public string UA { get; set; }
        public string DISPOSITIVO { get; set; }
        public string MOBILE { get; set; }
        public string PHONE { get; set; }
        public string TABLET { get; set; }
        public string OS { get; set; }
        public string USERAGENT { get; set; }
        public string LATITUDE { get; set; }
        public string LONGITUDE { get; set; }
        public decimal OPCION { get; set; }
        public string NOMBRE { get; set; }
        public string APEPAT { get; set; }
        public string APEMAT { get; set; }
    }
}