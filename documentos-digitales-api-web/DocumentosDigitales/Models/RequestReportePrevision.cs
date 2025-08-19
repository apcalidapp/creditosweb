using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class RequestReportePrevision
    {
        public string CODSOL {  get; set; }
        public string ASOID { get; set; }
        public string NUMDEU { get; set; }
        public string USUARIO { get; set; }
        public string TIPO { get; set; }
        public string PVSLBENNR { get; set; }
        public string PVSEXPNRO { get; set; }
    }
}