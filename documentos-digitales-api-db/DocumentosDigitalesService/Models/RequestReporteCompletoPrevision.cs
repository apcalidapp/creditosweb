using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitalesService.Models
{
    public class RequestReporteCompletoPrevision
    {
        public string ASOID { set; get; }
        public string PVSLBENNR { set; get; }
        public string NUMDEU { get; set; }
        public string USUARIO { get; set; }
    }
}