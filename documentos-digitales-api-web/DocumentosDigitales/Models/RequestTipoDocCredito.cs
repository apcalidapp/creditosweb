using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class RequestTipoDocCredito
    {
        public string ASOID { set; get; }
        public string CREDID { set; get; }
        public string CODTIPDOC { set; get; }
        public bool ENBLANCO { set; get; }
    }
}