using System;
using System.Collections.Generic;
using System.EnterpriseServices.Internal;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class ResponseAgendamiento
    {
        public List<PlanillaInfo> DATA { get; set; }
        public List<AgendamientoInfo> AGENDAMIENTOS { get; set; }
    }


    public class PlanillaInfo 
    { 
        public byte[] FIRMAJEF { get; set; }
        public string FECAGE { get; set; }
    }

    public class AgendamientoInfo 
    {
        public decimal REG { get; set; }
        public string CREFOTORG { get; set; }
        public string ASOAPENOM { get; set; }
        public string ASODNI { get; set; }
        public string ENTFIN { get; set; }
        public string ENTREC { get; set; }
        public string FECHACITA { get; set; }
        public string HORACITA { get; set; }
        public string ZIPIDCITA { get; set; }
        public string LUGARCITA { get; set; }
        public string DESBOV { get; set; }
        public Decimal MONCOMDEU { get; set; }
    }
}