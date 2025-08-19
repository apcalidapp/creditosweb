using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class RequestSolicitudDoc
    {
        public string ASOID { set; get; }
        public string IDEVAL { set; get; }
        public string CODTIPDOC { set; get; }
    }
}