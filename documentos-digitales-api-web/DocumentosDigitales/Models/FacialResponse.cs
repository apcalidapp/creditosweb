using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class FacialResponse
    {
        public bool IDENTIFICACION { set; get; }
        public string ASODNI { set; get; }
        public string NOMBRES { set; get; }
        public string APELLIDOPATERNO { set; get; }
        public string APELLIDOMATERNO { set; get; }
        public string CODIGOERROR { set; get; }
        public string[] DATOS { set; get; }
        public decimal ICONO { set; get; }
        public string MENSAJE { set; get; }
        public string ERROR { set; get; }
        public string APLICACION { set; get; }
        public string STACKTRACE { set; get; }
        public decimal? CODBIOFACIAL { set; get; }
        public string TOKEN { set; get; }
        public string FECREG { set; get; }
        public bool FLAGROSTRO { set; get; }
    }
}