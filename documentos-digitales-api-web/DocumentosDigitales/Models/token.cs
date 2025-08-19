using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class Token : Mensaje
    {
        public decimal TOKEN { get; set; }
        public string ASODNI { get; set; }
        public string ASOID { get; set; }
        public string CODAREA { get; set; }
        public string CODPRODUCTO { get; set; }
        public string AREADES { get; set; }
        public string PRODUCTODES { get; set; }
        public DateTime FECEXP { get; set; }
        public decimal INTENTOS { get; set; }
        public string ESTADO { get; set; }
        public string USUCRE { get; set; }
        public string USER { get; set; }
        public string FECCRE { get; set; }
        public string USUMOD { get; set; }
        public string FECMOD { get; set; }
        public decimal CODBIOFACIAL { get; set; }
        public string TOKENBIOFACIAL { get; set; }
        public string CAPTURAFACIAL { get; set; }
        public string CELULAR { get; set; }
        public string CORREO { get; set; }
        public string LPDP { get; set; }
        public string CANAL { get; set; }
        public decimal CODLEAD { get; set; }
    }
}