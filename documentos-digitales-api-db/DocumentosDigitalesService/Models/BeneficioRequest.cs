using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitalesService.Models
{
    public class BeneficioRequest
    {
        public decimal? CODSOL { get; set; }
        public string CODDOC { get; set; }
        public string TIPBENEF { get; set; }
    }
}