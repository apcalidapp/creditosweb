using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitalesService.Models
{
    public class AsociadoRequest
    {
       public string asoid{ get; set; }
       public string asoapepatdni{ get; set; }
       public string asoapematdni{ get; set; }
       public string asonomdni{ get; set; }
       public string celular{ get; set; }
       public string asodni{ get; set; }
       public string ugel{ get; set; }
       public string correo{ get; set; }
       public string dpto{ get; set; }
       public string nomcenedu{ get; set; }
       public string asofresnom{ get; set; }
       public string asoresnom{ get; set; }
       public string dirreg{ get; set; }
       public string asotelf1{ get; set; }
       public string asotelf2{ get; set; }
       public string provincia{ get; set; }
       public string distrito{ get; set; }
       public string asodir{ get; set; }
       public string codges{ get; set; }
       public string dni{ get; set; }
       public string tipo { get; set; }
       public string DESREFVIV { get; set; }
       public string LPDP { get; set; }
       public string ASOANIORESNOM{ get; set; }
       public byte[] imagen { get; set; }
       public string capturaFacial { get; set; }
       public string CODPARAM { get; set; }
       public string AFI_LPDP { get; set; }
       public decimal? CODARECARCONS { get; set; }
       public string UA { set; get; }
       public string DISPOSITIVO { set; get; }
       public string MOBILE { set; get; }
       public string PHONE { set; get; }
       public string TABLET { set; get; }
       public string OS { set; get; }
       public string USERAGENT { set; get; }
       public string LATITUDE { set; get; }
       public string LONGITUDE { set; get; }
       public string USUREG { get; set; }
        public string CODAPLI { get; set; }
        public string CODOPCION { get; set; }

    }
}