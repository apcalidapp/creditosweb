using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class CRE301_IMPRIME_DOC:Mensaje
    {
        public string CODTIPDOC { set; get; }
        public string ASOTIPID { set; get; }
        public string REGPENID { set; get; }
        public string PRESENCIAL { set; get; }
        public string IMPRIME { set; get; }
        public string NOMTIPDOC { set; get; }
    }
}