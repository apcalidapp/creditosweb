using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class CartaBeneficiariosCabEntity : Mensaje
    {
        public decimal CODCARBEN { get; set; }
        public decimal TIPOCANALCOD { get; set; }
        public string TIPOCANALDES { get; set; }
        public string ASODNI { get; set; }
        public string ASOAPENOM { get; set; }
        public string ASOTIPID { get; set; }
        public string ASODIR { get; set; }
        public string DPTOID { get; set; }
        public string DPTODES { get; set; }
        public string CIUDID { get; set; }
        public string CIUDDES { get; set; }
        public string ZIPID { get; set; }
        public string ZIPDES { get; set; }
        public string TELEFONO { get; set; }
        public string CELULAR { get; set; }
        public string CORREO { get; set; }
        public string ANIONOM { get; set; }
        public string FALLECIDO { get; set; }
        public string PORCENTAJETOTAL { get; set; }
        public string FEGRECEPCION { get; set; }
        public string CODESTDOC { get; set; }
        public string DESESTDOC { get; set; }
        public string ESTADO { get; set; }
        public string USUCRE { get; set; }
        public string FECCRE { get; set; }
        public string USUMOD { get; set; }
        public string FECMOD { get; set; }

        public byte[] FOTO { get; set; }
        public string TOKEN { get; set; }
        public string FECREG_FIRMA_BIO { get; set; }
        public bool INDENTIFIACION { get; set; }
        public string ASOAPEPATDNI { get; set; }
        public string DESMOTOTROS { get; set; }
        public string CODMOT { get; set; }
        public string DESMOT { get; set; }
        public string ASOAPEMATDNI { get; set; }
        public string TIPO { get; set; }
        public List<CartaBeneficiariosDetEntity> BENEFICIARIOS { get; set; }
    }
}