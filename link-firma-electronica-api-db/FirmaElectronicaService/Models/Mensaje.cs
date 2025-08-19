using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace FirmaElectronicaService.Models
{
    public class Mensaje
    {
        public int ICONO { set; get; }
        public string MENSAJE { set; get; }
        public string ERROR { set; get; }
        public string APLICACION { set; get; }
        public string STACKTRACE { set; get; }
        public decimal? INTENTO { set; get; }
        public int? CODGES { set; get; }
    }
}