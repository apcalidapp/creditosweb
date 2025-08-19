using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitalesService.Models
{
    public class FileResultCustom
    {
        public string contentType { set; get; }
        public byte[] fileContents { set; get; }
        public string fileName { set; get; }
    }
}