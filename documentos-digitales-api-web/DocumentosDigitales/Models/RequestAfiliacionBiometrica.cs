using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class RequestAfiliacionBiometrica
    {
        public FacialResponse fac {  get; set; }
        public string celular { get; set; }
        public string correo { get; set; }
        public string codproducto { get; set; }
        public string asodni { get; set; }
        public string usureg { get; set; }
        public string canal { get; set;}
        public string modalidad { get; set; }
        public string latitude { get; set; }
        public string longitude { get; set; }
        public string lpdp { get; set; }    
    }
}