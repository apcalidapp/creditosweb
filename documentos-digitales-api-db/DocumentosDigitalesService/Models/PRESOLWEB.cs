using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitalesService.Models
{
    public class PRESOLWEB
    {
        public string asodni { get; set; }
        public string token { get; set; }
        public string codbiofacial { get; set; }
        public string nombres { get; set; }
        public string apellidos { get; set; }
        public string celular { get; set; }
        public string correo { get; set; }
        public string fecemidoc { get; set; }
        public string fecexpdoc { get; set; }
        public string flgnocaduca { get; set; }
        public string flgvalidoreniec { get; set; }
        public string procesofinal { get; set; }
        public string usuario { get; set; }
        public string origen { get; set; }
        public string sfe_token { get; set; }
        public decimal? codlead { get; set; }
        public decimal? nrogescam { get; set; }
        public decimal? codaudio { get; set; }
        public string canal { get; set; }
        public string latitude { get; set; }
        public string longitude { get; set; }
        public string lpdp { get; set; }
    }
}