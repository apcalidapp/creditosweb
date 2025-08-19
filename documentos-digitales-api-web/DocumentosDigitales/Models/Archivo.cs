using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class Archivo
    {
        public string file {  get; set; }
        public string fileName { get; set; }
        public string contentType { get; set; }
        /*public Stream stream { get; set; }*/
        public byte[] bytes { get; set; }
        public decimal? orden { get; set; }
    }
}