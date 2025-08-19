using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitalesService.Models
{
    public class MensajeActivo
    {
        public string CODAPLI { set; get; }
        public string APLISER { set; get; }
        public string IP { set; get; }
        public string HOSTNAME { set; get; }
        public string MENSAJE { set; get; }
    }
}