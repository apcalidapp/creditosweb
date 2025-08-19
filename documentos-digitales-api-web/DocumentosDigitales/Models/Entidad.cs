using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class Entidad
    {
        public string usuario { get; set; }
        public string asoid { get; set; }
        public string credid { get; set; }
        public string coddoc { get; set; }
        public string codtipdoc { get; set; }
        public byte[] imgpdf01 { get; set; }
        public byte[] imgpdf02 { get; set; }
        public byte[] imgpdf03 { get; set; }
        public byte[] imgpdf04 { get; set; }
        public byte[] imgpdf05 { get; set; }
        public bool enblanco{ get; set; }
       
    }
}