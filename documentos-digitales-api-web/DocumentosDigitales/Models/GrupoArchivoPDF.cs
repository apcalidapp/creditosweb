using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class GrupoArchivoPDF
    {
        public string name { set; get; }
        public string file { set; get; }
        public List<ArchivoPDF> archivoPDFs = new List<ArchivoPDF>();
        public MemoryStream memStream { set; get; }
        public decimal? orden { set; get; }
    }
}