using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class ResponseTipoDocumentoPre
    {
        public string CODDOC {  get; set; }
        public string NOMDOC { get; set; }
        public decimal? ORDEN {  get; set; }
    }
}