using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class CRE301_DOCUMENTO:Mensaje
    {
        public byte[] BYTES { set; get; }
        public decimal? CODDOC { set; get; }
        public string NOMARC { set; get; }
        public string CODTIPDOC { set; get; }
        public string ASOID { set; get; }
        public string CREDID { set; get; }
        public decimal? CODEST { set; get; }
        public string GUID { set; get; }
        public string NAMEFILE { set; get; }
        public string USUREG { set; get; }
    }
}