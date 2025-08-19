using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class SIO_SOLICITUD_BENEFICIO_ADJ:Mensaje
    {
        public decimal? CODADJ { set; get; }
        public decimal? CODSOL { set; get; }
        public string CODDOC { set; get; }
        public string NOMARC { set; get; }
        public byte[] FILEBYTES { set; get; }
        public decimal? ESTARC { set; get; }
        public string USUREG { set; get; }
        public decimal? orden { set; get; }
    }
}