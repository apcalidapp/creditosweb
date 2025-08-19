using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class PagoEntity:Mensaje
    {
        public decimal CRECUOTA { set; get; }
        public string CREDID { set; get; }
        public decimal CREAMORT { set; get; }
        public decimal CREINTERES { set; get; }
        public decimal MONCOBDESGRAV { set; get; }
        public decimal CREFLAT { set; get; }
        public decimal CREMTOCOB { set; get; }
        public string NROOPE { set; get; }
        public string FREG { set; get; }
        public decimal INT_FIN_PAG_IP { set; get; }
    }
}