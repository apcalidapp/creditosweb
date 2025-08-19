using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{

    public class DetalleReporteFsc
    {
        public List<Cabecera> CABECERA { get; set; }
        public List<Detalle> DETALLE { get; set; }
    }

    public class Cabecera
    {
        public string USEID { get; set; }
        public string ASOCODMOD { get; set; }
        public string ASOAPENOMDNI { get; set; }
        public string NUM_DEU { get; set; }
        public string FEC_APL_FSC { get; set; }
        public string FORPAGID { get; set; }
        public string FORPAGODES { get; set; }
        public string OFI_CREACION { get; set; }
        public string OFDESNOM { get; set; }
        public string ASOID { get; set; }
        public double? DEUFONSOL { get; set; }
        public double? DEVFONSOL { get; set; }
        public double? SALFONSOL { get; set; }
        public double? IMPDEVFSCEXC { get; set; }
        public double? EXCDEV { get; set; }
        public double? EXCXDEV { get; set; }
        public string USUNOM { get; set; }
        public string FEC_TRANS { get; set; }
        public string HOR_TRANS { get; set; }
    }

    public class Detalle
    {
        public string ASOID { get; set; }
        public string NUM_DEU { get; set; }
        public string COR_COB_DEU { get; set; }
        public string TIP_MOV_DEU { get; set; }
        public double IMP_COB_DEU { get; set; }
        public string USU_COB_DEU { get; set; }
        public string FEC_COB_DEU { get; set; }
        public string HOR_COB_DEU { get; set; }
        public string BANCOID { get; set; }
        public string CCBCOID { get; set; }
        public double? DEVOLUCION { get; set; }
        public double? APLICACION { get; set; }
        public double? COBRADO { get; set; }
        public string NROOPE { get; set; }
        public string FOPERAC { get; set; }
        public string AREAID { get; set; }
        public string FORPAGID { get; set; }
        public string FORPAGABR { get; set; }
        public string EST_COB_COD { get; set; }
        public string EST_COB_DES { get; set; }
        public string OFI_CREACION { get; set; }
        public string ANO_COB { get; set; }
        public string MES_COB { get; set; }
        public string FEC_CRE_COB_FSC { get; set; }
        public double? IMP_EXC_DEV { get; set; }
        public double? IMP_EXC_APL { get; set; }
        public double? IMP_EXC_DEV1 { get; set; }
        public double? NUM_DEV_EXC { get; set; }
        public string OBS_COB_DEU { get; set; }
        public string OFDESNOM { get; set; }
    }

    
}