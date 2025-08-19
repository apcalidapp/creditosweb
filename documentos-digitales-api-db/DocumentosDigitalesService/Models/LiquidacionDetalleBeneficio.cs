using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitalesService.Models
{
    public class LiquidacionDetalleBeneficio
    {   
        public string DESCR { get; set; }
        public decimal? MONTO { get; set; }
        public string TIPDES { get; set; }
    }
}