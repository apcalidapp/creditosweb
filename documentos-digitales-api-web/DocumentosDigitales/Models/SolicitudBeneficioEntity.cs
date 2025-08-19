using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class SolicitudBeneficioEntity:Mensaje
    {
        public string ASOID;
        public decimal CODSOL;
        public string TIPSOL;
        public string ASODNI;
        public string ASODIR; 
        public string ZIPID;
        public string CELULAR;
        public string TELFIJO;
        public string CORREO;
        public string TIPDESEID;
        public string ASORESNOM;
        public string ASOFRESNOM; 
        public string NROCTA;
        public string CAMCTA;
        public string FIRMADOC;
        public decimal NROINTENTOFACIAL;       
        public string AUTDATOS;
        public string CODESTSOL; 
        public string ESTAREG;
        public string FECREG;
        public string USUREG;
        public string FECMOD;
        public string USUMOD;
        public decimal CODBIOFACIAL;
        public string TOKEN;
        public byte[] FOTO;
        public string FECREG_FIRMA_BIO;

        public string ASOCODMOD;
        public string ASOAPENOMDNI;
        public string ASOAPEPAT;
        public string ASOAPEMAT;
        public string ASOAPENOM;
        public string DPTO_DOM;
        public string PROV_DOM;
        public string DIST_DOM;
        public string UBIGEO_DIR;
        public string NOMCENEDU;
        public string DPTO_LAB;
        public string PROV_LAB;
        public string DIST_LAB;
        public string ASORESCESE;
        public string ASOFRESCESE;
        public decimal TIPOCANALCOD;
        public string USUARIOIMP;
        public string FECHAHORAIMP;
        public string FECHAHORAREG;
        public string NROCARGO;
        public string OFDESNOM;
        public string PLAZOATENCION;
        public string CODTIPORETIRO;
        public string CARGOUSUREC { set; get; }
        public string CARGOOFIREC { set; get; }
    }
}