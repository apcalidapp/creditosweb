using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitalesService.Models
{
    public class SIO_CARTA_BEN_MOV
    {
        public string ASODNI { set; get; }
        public decimal? CODCARBEN { set; get; }
        public string USUREG { set; get; }
        public decimal? CODBIOFACIAL { set; get; }
        public string TOKEN { set; get; }
        public string PROCESOFINAL { set; get; }
        public List<ArchivoEntity> ARCHIVOS = new List<ArchivoEntity>();
    }
}