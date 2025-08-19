using System;
using System.Collections.Generic;
using Newtonsoft.Json;

namespace DocumentosDigitales.Models {
    public class CuentaIndividualData
    {
        public List<Resultado> RESULTADO { get; set; }
        public List<Cabecera> CABECERA { get; set; }
        public List<Detalle> DETALLE { get; set; }
        public List<ResultadoTotal> RESULTOTAL { get; set; }
        public List<Aporte> APORTES { get; set; }
        public List<AporteNoPagado> NOAPORTES { get; set; }
        public List<DetalleAcumulado> DETALLE_ACUM { get; set; }
        public List<DetalleAcumulado> DETALLEXULTANIO { get; set; }
        public List<AportesDespuesCese> APORTESDESPUESCESE { get; set; }
        public List<AplicacionCCI> APLICACIONCCI { get; set; }


        public class Resultado
        {
            public string ASOID { get; set; }
            public double SUCCESS { get; set; }
            public string RESPONSE { get; set; }
            public string FECHA { get; set; }
            public string HORA { get; set; }
            public string USUNOM { get; set; }
        }

        public class Cabecera
        {
            public string ASOID { get; set; }
            public string CENEDUID { get; set; }
            public string ASONOMBRES { get; set; }
            public string ASOAPENOM { get; set; }
            public string ASOAPENOMDNI { get; set; }
            public string ASODIR { get; set; }
            public string ASODNI { get; set; }
            public string ZIPID { get; set; }
            public string UBIGEO_PERSONAL { get; set; }
            public string ASOTELF1 { get; set; }
            public string ASOTELF2 { get; set; }
            public string ASOCODMOD { get; set; }
            public string NIVEDU_DES { get; set; }
            public string UGEL { get; set; }
            public string ASOFRESNOM { get; set; }
            public string ASORESNOM { get; set; }
            public string FECCAL { get; set; }
            public string ANIO_NOMBRAMIENTO { get; set; }
            public string CARTA_AUTORIZACION { get; set; }
            public string ULTIMO_APORTE { get; set; }
            public string IE { get; set; }
            public string CENTRO_PROBLADO { get; set; }
            public string UBIGEO_LABORAL { get; set; }
            public double? MONPEN { get; set; }
            public string SALDOA { get; set; }
            public string LIQUIDACION { get; set; }
            public string FECHAGENERACION { get; set; }
            public string ASOFRESCESE { get; set; }
            public string REGPENABR {  get; set; }
            public string ASORESCESE { get; set; }
            public string ULTANO {  get; set; }
        }

        public class Detalle
        {
            public double? ORDEN { get; set; }
            public string DESCRIPCION { get; set; }
            public double? INTERES { get; set; }
            public double? BONUS { get; set; }
            public double? APORTE { get; set; }
            public double? SALDO { get; set; }
        }

        public class ResultadoTotal
        {
            public double? APORTES { get; set; }
            public double? ACUMESANT { get; set; }
            public double? CAPITAL { get; set; }
            public double? INTERESES { get; set; }
            public double? BONOS { get; set; }
            public double? SALDO { get; set; }
            public double? TOTAL { get; set; }
            public double? APO { get; set; }
            public double? BON { get; set; }
            public double? INTE { get; set; }
            public double? RENTABILIDAD { get; set; }
        }

        public class Aporte
        {
            public string APOANO { get; set; }
            public double? APOVALOR { get; set; }
        }

        public class AportesDespuesCese
        {
            public string APOSEC { get; set; }
            public string USENOM { get; set; }
            public double TRANSMTO { get; set; }
        }

        public class AporteNoPagado
        {
            public string APOANO { get; set; }
            public string APOMES { get; set; }
            public string MES { get; set; }
            public double MONTO_APORTE { get; set; }
            public double MONTO_APORTADO { get; set; }
            public double MONTO_PENDIENTE { get; set; }
        }

        public class DetalleAcumulado
        {
            public string ANO { get; set; }
            public string MES { get; set; }
            public double ACUMESANT { get; set; }
            public double CAPITAL { get; set; }
            public double INTCAPACU { get; set; }
            public double BONOS { get; set; }
            public double ACUMULADO { get; set; }
        }

        public class AplicacionCCI
        {
            public string CODAPLICA { get; set; }
            public string ASOID { get; set; }
            public string ASOTIPID { get; set; }
            public string PERAPL { get; set; }
            public string CREDID { get; set; }
            public double MONAPL { get; set; }
            public string PERCONT { get; set; }
            public string FLGCONT  { get; set; }
            public string FECREG { get; set; }
            public string USUCREA { get; set; }
            public string NUMLIQBEN { get; set; }
        }
    }

}
