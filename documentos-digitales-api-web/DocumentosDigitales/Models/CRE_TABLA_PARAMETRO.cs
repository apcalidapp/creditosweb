using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class CRE_TABLA_PARAMETRO : Mensaje
    {
        public string OPCION { set; get; }
        public string CODTAB { set; get; }
        public string CODDET { set; get; }
        public string DESTAB { set; get; }
        public string VALDES1 { set; get; }
        public string VALDES2 { set; get; }
        public string VALDES3 { set; get; }
        public string VALDES4 { set; get; }
        public string VALDES5 { set; get; }
        public decimal? VALNUM1 { set; get; }
        public decimal? VALMUM2 { set; get; }
        public decimal? VALNUM3 { set; get; }
        public decimal? VALNUM4 { set; get; }
        public decimal? VALNUM5 { set; get; }
    }
}