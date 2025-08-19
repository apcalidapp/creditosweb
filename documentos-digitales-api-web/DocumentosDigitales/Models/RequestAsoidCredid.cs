using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class RequestAsoidCredid
    {
        /// <summary>
        /// Código de asociado
        /// </summary>
        public string ASOID { set; get; }
        /// <summary>
        /// Número de credito
        /// </summary>
        public string CREDID { set; get; }
    }
}