using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class CompraDeudaEntity : Mensaje
    {
       public decimal CODCOMDEU {get; set;}
       public decimal? CODLEADDET {get; set;}
       public string ASOID {get; set;}
       public string ASOAPENOM {get; set;}
       public string CODESTDEU {get; set;}
       public string CODENT {get; set;}
       public string NOMENTBAN {get; set;}
       public string ABRENTBAN {get; set;}
       public decimal? MONTOENTIDAD {get; set;}
       public decimal? CUOTAENTIDAD {get; set;}
       public string FECHACITA {get; set;}
       public string HORACITA {get; set;}
       public string LUGARCITA { get; set; }
        public string NOMAGE { get; set;}
        public string TIPDESEID { get; set;}
        public string TIPDESEIDCD { get; set; }
        public string CODAGE { get; set;}


    }
}