using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitalesService.Models
{
    public class CRE301_DOCUMENTO
    {
        public decimal? OPCION { set; get; }
        public string ASOID { set; get; }
        public string CREDID { set; get; }
        public string TIPOFIRMA { set; get; }
        public string USUREG { set; get; }
        public string TIPODOC { set; get; }
        public byte[] BYTES { set; get; }
        public decimal? CODBIOFACIAL { set; get; }
        public string RECOGERDOC { set; get; }
        public string TOKEN { set; get; }
        public string NOMBREFILE { set; get; }
    }
}