using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class RequestCredito
    {
        public decimal opcion { set; get; }
        public string asoapenom { set; get; }
        public string email { set; get; }
        public string asodni { set; get; }
        public string asoid { set; get; }
        public string credid { set; get; }
        public string usureg { set; get; }
        public string capturaFacial { set; get; }
        public bool cortar { set; get; }
        public string recogerdoc { set; get; }
        public string aplicacion{ set; get; }
}
}