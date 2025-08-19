using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class RequestCmisObject
    {
        public string User { set; get; }
        public string Password { set; get; }
        public string Id { set; get; }
        public string Name { set; get; }
        public string ParentId { set; get; }
    }
}