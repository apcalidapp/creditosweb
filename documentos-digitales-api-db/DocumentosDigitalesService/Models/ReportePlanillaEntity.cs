using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitalesService.Models
{
    public class ReportePlanillaEntity
    {
        public string ASODNI { set; get; }
        public string ASOAPENOM { set; get; }
        public List<ReportePlanillaInformacionEntity> INFORMACIONE { set; get; }
        public List<ReportePlanillaConceptoEntity> CONCEPTOS { set; get; }

    }
}