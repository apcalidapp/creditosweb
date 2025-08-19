using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class RequestSolicitud
    {
        public decimal CODLEAD { set; get; }
        public decimal NROGESCAM { set; get; }
        public decimal CODAUDIO { set; get; }
        public string ASODNI { set; get; }        
        public string FECREG { set; get; }
        public string CANAL { set; get; }
        public string TOKEN { set; get; }
        public string LPDP { set; get; }
        public string USER { set; get; }
    }
}