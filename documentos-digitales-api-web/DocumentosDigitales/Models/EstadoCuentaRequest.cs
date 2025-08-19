using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class EstadoCuentaRequest
    {
        public string ASOID { set; get; }
        public string CREDID { set; get; }
        public bool ENCRIPTADO { set; get; }
    }
}