using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class ResponseReconocimiento
    {
        public decimal ICONO { set; get; }
        public string MENSAJE { set; get; }
        public decimal? INTENTO { set; get; }
        public int INTENTOFALTANTE { set; get; }
        public string ERROR { set; get; }
        public string APLICACION { set; get; }
        public string STACKTRACE { set; get; }
        public int CODSOL {  set; get; }
    }
}