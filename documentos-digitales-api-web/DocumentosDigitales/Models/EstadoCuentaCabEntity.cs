using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class EstadoCuentaCabEntity
    {
        public string ASOID { set; get; }
        public string CREDID { set; get; }
        public string ASODNI { set; get; }
        public string CREESTADODES { set; get; }
        public string ASOAPENOM { set; get; }
        public string ASODIR { set; get; }
        public string ASOCODMOD { set; get; }
        public string ASOTIPID { set; get; }
        public string ASOTIPDES { set; get; }
        public string CREFOTORG { set; get; }
        public string REGPENDES { set; get; }
        public string DPTODES { set; get; }
        public string CIUDDES { set; get; }
        public string ZIPDES { set; get; }
        public string TIPCREID { set; get; }
        public string TIPCREDES { set; get; }
        public decimal CRENUMCUO { set; get; }
        public decimal CREMTOOTOR { set; get; }
        public decimal CREMTO { set; get; }
        public decimal TOTAPAGAR { set; get; }
        public decimal TOTPAGADO { set; get; }
        public decimal SALDOPORPAGAR { set; get; }
        public decimal SALDOPAGOHOY { set; get; }
        public string INICIO { set; get; }
        public string FINAL { set; get; }
        public decimal TOT_MOR { set; get; }
        public decimal TOT_VEN { set; get; }
        public decimal TOT_DIF { set; get; }
        public decimal SALDOVENCIDO { set; get; }
        public decimal TOT_PEN { set; get; }
        public decimal INT_FUTURO { set; get; }
        public decimal PROCESO { set; get; }
        public decimal MONINTPRO { set; get; }
        public string FECHA_ACTUAL { set; get; }
        public decimal SALCAP { set; get; }
        public string FECPAG { set; get; }
    }
}