using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class Documentos
    {
        public decimal token { get; set; }
        public int nrodoc { get; set; }
        public string nomdoc { get; set; }
        public byte[] ARCDATA { get; set; }
        public string estado { get; set; }
        public string URL_SER_FIRMA { get; set; }
        public decimal TIEMPOEXP { get; set; }
        public decimal NROINTENTOS { get; set; }
        public decimal NROPETTOKEN { get; set; }
    }
}