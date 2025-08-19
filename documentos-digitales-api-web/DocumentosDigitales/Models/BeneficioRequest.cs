using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class BeneficioRequest
    {
        public decimal CODSOL { get; set; }
        public string CODDOC { get; set; }
        public string TIPBENEF { get; set; }
        public bool FIRMADIGITAL { get; set; }
    }
}