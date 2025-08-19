using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class RequestProcesoLog
    {
        public string ASOID { get; set; }
        public string ASODNI { get; set; }
        public string CODAPLI { get; set; }
        public string CODTABNOM { get; set; }
        public string CODTABVAL { get; set; }
        public string DESLOG { get; set; }
        public string USUREG { get; set; }
        public string UA { set; get; }
        public string DISPOSITIVO { set; get; }
        public string MOBILE { set; get; }
        public string PHONE { set; get; }
        public string TABLET { set; get; }
        public string OS { set; get; }
        public string USERAGENT { set; get; }
        public string IP_PUBLICA { set; get; }
        public string LATITUDE { set; get; }
        public string LONGITUDE { set; get; }
        public string IDACC { set; get; }
        public string CODPRO { set; get; }
    }
}