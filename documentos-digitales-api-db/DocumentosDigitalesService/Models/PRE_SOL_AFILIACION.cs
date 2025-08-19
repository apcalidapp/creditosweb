using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitalesService.Models
{
    public class PRE_SOL_AFILIACION
    {
        public string dni {get; set;}
        public string token { get; set; }
        public string cad_pdf { get; set; }
        public byte[] cad_byte_pdf { get; set; }
        public string da1_pdf { get; set; }
        public byte[] da1_byte_pdf { get; set; }
        public string da2_pdf { get; set; }
        public byte[] da2_byte_pdf { get; set; }


        public string email { get; set; }
        public string celular { get; set; }
        public string lpdp { get; set; }
        public string lui { get; set; }
        public string s { get; set; }
        public string fecha { get; set; }
        public string tipoafiliacion { get; set; }
        public string formaafiliacion { get; set; }
        public string telefono { get; set; }
        public string nombres { get; set; }
        public string apellidos { get; set; }
        public string dptoid { get; set; }
        public string codtelf { get; set; }
        public string hora { get; set; }
        public string comentario { get; set; }
        public string mediovirtual { get; set; }
        public string cadapsnombre_img { get; set; }
        public byte[] cadaps_img { get; set; }
        public string cadapsnombre_pdf { get; set; }
        public byte[] cadaps_pdf { get; set; }
        public string declanombre1_img { get; set; }
        public byte[] decla1_img { get; set; }
        public string declanombre1_pdf { get; set; }
        public byte[] decla1_pdf { get; set; }
        public string declanombre2_img { get; set; }
        public byte[] decla2_img { get; set; }
        public string declanombre2_pdf { get; set; }
        public byte[] decla2_pdf { get; set; }
        public string lpdpnombre_img { get; set; }
        public byte[] lpdp_img { get; set; }
        public string lpdpnombre_pdf { get; set; }
        public byte[] lpdp_pdf { get; set; }
        public string fecemidoc { get; set; }
        public string fecexpdoc { get; set; }
        public string flgnocaducadoc { get; set; }
        public string codigofacial { get; set; }
    }
}