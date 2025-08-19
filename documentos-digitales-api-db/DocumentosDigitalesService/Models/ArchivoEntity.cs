using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitalesService.Models
{
    public class ArchivoEntity
    {
        public byte[] FILE { get; set; }
        public string TIPODOC { get; set; }
    }
}