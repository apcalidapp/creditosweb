using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class CartaBeneficiariosDetEntity:Mensaje
    {
        public decimal CODBENEFICIARIO { get; set; }
        public decimal CODCARBEN { get; set; }
        public decimal NRO { get; set; }
        public string PRIMERNOM { get; set; }
        public string SEGUNDONOM { get; set; }
        public string APEPAT { get; set; }
        public string APEMAT { get; set; }
        public string DNI_BEN { get; set; }
        public string CODPAR { get; set; }
        public string DESPAR { get; set; }
        public string PARENTESCO { get; set; }
        public decimal PORCENTAJE { get; set; }
        public string DESESTDOC { get; set; }
        public string ESTADO { get; set; }
        public string USUCRE { get; set; }
        public string FECCRE { get; set; }
        public string USUMOD { get; set; }
        public string FECMOD { get; set; }
    }
}