using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitalesService.Models
{
    public class SIO_CONTROL_ERROR
    {
        public string CODAPLI { set; get; }
        public string APLISER { set; get; }
        public string ASODNI { set; get; }
        public string IP { set; get; }
        public string IP_REMOTO { set; get; }
        public string HOSTNAME { set; get; }
        public string DESERR { set; get; }
        public string USUREG { set; get; }
        public string STACKTRACE { set; get; }
    }
}