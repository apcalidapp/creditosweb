using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace FirmaElectronicaService.Models
{
    public class Token
    {
        public decimal? token {get; set; }
        public string asodni {get; set; }
        public string asoid { get; set; }
        public string codarea {get; set; }
        public string codproducto {get; set; } 
        public string areades  {get; set; }
        public string productodes {get; set; }
        public DateTime fecexp {get; set; }
        public decimal? intentos {get; set; }
        public string estado {get; set; }
        public string usucre {get; set; }
        public string user { get; set; }
        public string feccre {get; set; }
        public string usumod {get; set; }
        public string fecmod { get; set; }
        public int codbiofacial { get; set; }
        public string tokenbiofacial { get; set; }
        public string opcion { get; set; }
        public string lpdp { get; set; }
        public string credid { get; set; }

    }
}