using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class ResponseCmisObject : Mensaje
    {
        public string Id { set; get; }
        public string Name { set; get; }
        public string ParentId { set; get; }
        public string Path { set; get; }
        public string BaseTypeId { set; get; }
        public string ObjectId { set; get; }
        public string MimeType { set; get; }
    }
}