using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace FirmaElectronicaService.Models
{
    public class Documentos
    {
        public int token { get; set;}
        public int nrodoc { get; set;}
        public string nomdoc { get; set;}
        public byte[] documento { get; set;}
        public string estado { get; set;}
        public string URL_SER_FIRMA { get; set; }
        public int TIEMPOEXP { get; set; }
        public int NROINTENTOS { get; set; }

    }
}