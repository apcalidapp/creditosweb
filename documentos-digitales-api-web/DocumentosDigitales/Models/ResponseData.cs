using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class ResponseData :Mensaje
    {
        public string TOKEN { set; get; }
        public decimal? NROREG { set; get; }
    }
}