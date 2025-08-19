using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class ArchivoPDF
    {
        public byte[] Bytes { set; get; }
        public string file { set; get; }
        public string name { set; get; }
        public string contentType { set; get; }
        public decimal? orden{ set; get; }
    }
}