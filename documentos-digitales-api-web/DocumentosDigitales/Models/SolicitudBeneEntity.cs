using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class SolicitudBeneEntity: Mensaje
    {
        public decimal CODSOL { get; set; }
        public string TIPSOL { get; set; }
        public string ASODNI { get; set; }
        public string NOMAPE { get; set; }
        public string FECREG { get; set; }
        public string ASESOR { get; set; }
        public decimal TIPDESEID { get; set; }
        public decimal VOUCHER { get; set; }
    }
}