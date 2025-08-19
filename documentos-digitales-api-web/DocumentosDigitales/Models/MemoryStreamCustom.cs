using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class MemoryStreamCustom
    {
        public MemoryStream memoryStream { set; get; }
        public string ContentType { set; get; }
        public string FileName { set; get; }
        public string Name { set; get; }
    }
}