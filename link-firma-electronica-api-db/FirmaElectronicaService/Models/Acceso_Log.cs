using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace AfiliacionDerramaService.Models
{
    public class Acceso_Log
    {
        public string ASOID{ get; set; }
        public string DNI{ get; set; }
        public string IP_PUBLICA{ get; set; }
        public string LATITUDE{ get; set; }
        public string LONGITUDE{ get; set; }
        public string MOBILE{ get; set; }
        public string OS{ get; set; }
        public string PAGINA{ get; set; }
        public string PHONE{ get; set; }
        public string TABLET{ get; set; }
        public string UA{ get; set; }
        public string USERAGENT{ get; set; }
        public string DISPOSITIVO{ get; set; }
        public string APLICACION{ get; set; }
        public string TIPOAPLICACION{ get; set; }
    }
}