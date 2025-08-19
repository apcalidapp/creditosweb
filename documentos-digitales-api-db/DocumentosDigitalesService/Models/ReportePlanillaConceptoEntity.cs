using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitalesService.Models
{
    public class ReportePlanillaConceptoEntity
    {
        public string ASODNI { set; get; }
        public string ASOID { set; get; }
        public string IDEVAL { set; get; }
        public string CREDID { set; get; }
        public string TIPO { set; get; }
        public string INFORMACION { set; get; }
        public decimal? PERIODO1 { set; get; }
        public decimal? PERIODO2 { set; get; }
        public decimal? PERIODO3 { set; get; }
        public decimal? PERIODO4 { set; get; }
        public decimal? PERIODO5 { set; get; }
        public decimal? PERIODO6 { set; get; }
        public string FECREG { set; get; }
        public string USUREG { set; get; }
    }
}