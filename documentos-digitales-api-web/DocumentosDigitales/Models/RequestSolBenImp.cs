using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class RequestSolBenImp
    {
        public string USUIMP { get; set; }
        public decimal? CODSOL { get; set;}
        public decimal? TIPSOL { get; set; }
        public string ASODNI { get; set; }
    }
}