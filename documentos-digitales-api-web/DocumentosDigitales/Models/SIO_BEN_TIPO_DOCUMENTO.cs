using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class SIO_BEN_TIPO_DOCUMENTO : Mensaje
    {
        public int? OPCION { set; get; }
        public string CODDOC { set; get; }
        public string NOMDOC { set; get; }
        public string TIPODOC { set; get; }
    }
}