using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitalesService.Models
{
    public class SIO_SOLICITUD_BENEFICIO_CAB
    {
        public decimal? CODSOL { set; get; }
        public string TIPSOL { set; get; }
        public string ASODNI { set; get; }
        public string ASOID { set; get; }
        public string ASODIR { set; get; }
        public string ZIPID { set; get; }
        public string CELULAR { set; get; }
        public string TELFIJO { set; get; }
        public string CORREO { set; get; }
        public string TIPDESEID { set; get; }
        public string ASORESNOM { set; get; }
        public string ASOFRESNOM { set; get; }
        public string NROCTA { set; get; }
        public string CAMCTA { set; get; }
        public string FIRMADOC { set; get; }
        public decimal? NROINTENTOFACIAL { set; get; }
        public decimal? CODBIOFACIAL { set; get; }
        public string FLG_OBS { set; get; }
        public string TOKEN { set; get; }
        public string AUTDATOS { set; get; }
        public string USUREG { set; get; }
        public string TIPODOC { set; get; }
        public string OPCION { set; get; }
        public byte[] FILEBYTES { set; get; }
        public string capturaFacial { set; get; }
    }
}