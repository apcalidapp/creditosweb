using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class SIO_NOMBRE_FILE_MAE:Mensaje
    {
        public string PREFIJO { set; get; }
        public string USUREG { set; get; }
        public string NAMEFILE { set; get; }
    }
}