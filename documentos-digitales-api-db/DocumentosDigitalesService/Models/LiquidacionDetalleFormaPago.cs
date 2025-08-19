using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitalesService.Models
{
    public class LiquidacionDetalleFormaPago
    {
        public string DESCR { get; set; }
        public string PVSLCONCE { get; set; }
        public decimal? PVSLMONTO { get; set; }
        public string PVSLNOFC { get; set; }
        public string NROCHEQUE { get; set; }
        public string PVSLNVOU { get; set; }
        public string PVSLDNIBEN { get; set; }
        public string PVSNOMBRE { get; set; }
        public string FORPAGOID { get; set; }
       
        
         
    }
}