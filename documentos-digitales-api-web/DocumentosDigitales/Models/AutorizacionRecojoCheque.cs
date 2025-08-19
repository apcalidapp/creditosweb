using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class AutorizacionRecojoCheque
    {
        public Dato[] DATOS {  get; set; }
        public Item[] LISTA { get; set; }
       
    }

    public class Dato {
        public string OFICIO {  get; set; }
        public decimal TOTAL { get; set; }
        public string NUMAUT {  get; set; }
        public string FECAUT { get; set; }
        public string FECINF { get; set; }
    }


    public class Item { 
        public decimal REG {  get; set; }
        public string ASODNI { get; set; }
        public string ASOAPENOM { get; set; }
        public string NOMAGE { get; set; }
        public string DIRAGE { get; set; }
        public string UBIGEO { get; set; }
        public decimal MONTO {  get; set; }
    }
}