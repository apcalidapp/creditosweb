using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class CalificacionBeneEntity: Mensaje
    {
        public string CODCALCAM { get; set; }
        public string DESCRIPCION { get; set; }
        public string DETALLE { get; set; }
        public string VALOR { get; set; }
        public decimal N { get; set; }
        public string VALORES { get; set; }
    }
}