using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitalesService.Models
{
    public class ReporteCentralRiesgoEntity
    {
        public string TIPO_DOCUMENTO { set; get; }
        public string FUENTE { set; get; }
        public string ASODNI { set; get; }
        public string ASOAPENOM { set; get; }
        public string FECREP { set; get; }
        public List<DeudaSBSEntity> DEUDASBS { set; get; }
        public List<DeudaEntidadesEntity> ENTIDADES { set; get; }
    }
}