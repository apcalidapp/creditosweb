using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitalesService.Models
{
    public class InformeDesembolsoCab
    {
        public decimal CODINF {  get; set; }
        public string NUMINF { get; set; }
        public string CREANO { get; set; }
        public string FECINF { get; set; }
        public string FECINFCOM { get; set; }
        public string NOMAPE { get; set; }
        public string NOMCAR { get; set; }
        public decimal? MONTOT { get; set; }
        public decimal? CODCONTIPO { get; set; }
        public decimal? MONTOTOT { get; set; }
        public string TIPDESEID { get; set; }        
        public string TIPDESEDES { get; set; }
        public string CANTIDAD_REGISTROS { get; set; }
        public string CANTIDAD_OFICIOS { get; set; }
        public string CANTIDAD_OPERACIONES { get; set; }

        
            

    }
}