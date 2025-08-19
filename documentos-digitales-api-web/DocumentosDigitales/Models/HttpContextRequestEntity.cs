using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class HttpContextRequestEntity
    {
        public string AUTHORIZATION { set; get; }
        public string ORIGIN { set; get; }
        public string IP_REMOTO { set; get; }
        public string URL_EJECUTADO { set; get; }
        public List<ContextRequestParamEntity> PARAMETERS { set; get; }
    }
}