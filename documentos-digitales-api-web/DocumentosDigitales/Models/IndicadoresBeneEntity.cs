using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class IndicadoresBeneEntity: Mensaje
    {
        public string PERULTAPO { get; set; }
        public string CREDITO_VIGENTE { get; set; }
        public string SALDO_FSC { get; set; }
    }
}