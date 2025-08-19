using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class RequestSendDocCredito
    {
        /// <summary>
        /// Código de asociado
        /// </summary>
        public string ASOID { set; get; }
        /// <summary>
        /// Número de credito
        /// </summary>
        public string CREDID { set; get; }
        /// <summary>
        /// Correo electrónico
        /// </summary>
        public string EMAIL { set; get; }
        /// <summary>
        /// Código de aplicación
        /// </summary>
        public string CODAPLI { set; get; }
        /// <summary>
        /// Usuario de registro
        /// </summary>
        public string USUREG { set; get; }
    }
}