using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitalesService.Models
{
    public class InformeDesembolsoDet
    {
         public string TIPDESEID { get; set; }
        public string TIPDESEDES { get; set; }
        public string FREG { get; set; }
        public string NOFID { get; set; }        
        public string CODOFICIO { get; set; }
        public string MOV_TOT { get; set; }        
        public decimal? MONTOTOT { get; set; }

    }
}