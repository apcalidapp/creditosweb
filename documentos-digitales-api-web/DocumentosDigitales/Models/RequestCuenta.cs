using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class RequestCuenta
    {
        public string asoid { set; get; }
        public string email { set; get; }
        public string celular { set; get; }
        public string periodo { set; get; }
        /// <summary>
        /// S= GENERAR CUENTA INDIVIDUAL EN CADA TRIMESTRE CERRADO
        /// N= GENERAR CUENTA INDIVIDUAL AL CIERRE DEL MES A LA FECHA
        /// </summary>
        public string istrim { set; get; }
    }
}