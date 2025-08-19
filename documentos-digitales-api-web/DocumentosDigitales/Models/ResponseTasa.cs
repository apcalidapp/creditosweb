using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class ResponseTasa:MensajeDeprecate
    {
        public string TASA_PROM{set;get;}
        public decimal PORINT{set;get;}
        public decimal? TASINT_MAX { set; get; }
        public decimal CRENUMCUO{set;get;}
        public decimal CRECUOTA{set;get;}
        public decimal CREMTOOTOR{set;get;}
        public decimal? CUOTA_MAX{set;get;}
        public decimal CUOTA_AHORRO{set;get;}
        public decimal TOTAL_AHORRO{set;get;}
    }
}