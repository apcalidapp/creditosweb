using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitalesService.Models
{
    public class PRESOLWEBDOC
    {
        public string codsol { get; set; }
        public string nomarc { get; set; }
        public string codtipdoc { get; set; }
        public byte[] arcdata { set; get; }
        public string usuario { get; set; }
    }
}