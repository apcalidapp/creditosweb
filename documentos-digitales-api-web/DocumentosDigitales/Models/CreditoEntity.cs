using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class CreditoEntity : Mensaje
    {
        /// <summary>
        /// Código de asociado
        /// </summary>
        public string ASOID { set; get; }
        /// <summary>
        /// Número de crédito
        /// </summary>
        public string CREDID { set; get; }
        /// <summary>
        /// DNI del asociado
        /// </summary>
        public string ASODNI { set; get; }
        public string ASOCODMOD { set; get; }
        public string CONDICION_DOCENTE { set; get; }
        public string ASOAPENOM { set; get; }
        public string OFICINA { set; get; }
        public string UGEL { set; get; }
        public decimal CREMTOGIR { set; get; }
        public string CREFOTORG { set; get; }
        public string TIPO_CREDITO { set; get; }
        public string TIPO_DESEMBOLSO { set; get; }
        public decimal CREMTOOTOR { set; get; }
        public decimal CUOTA_SIN_AJUSTE { set; get; }
        public decimal CRENUMCUO { set; get; }
        public decimal MESGRA { set; get; }
        public decimal INTERES_PERIODO_GRACIA { set; get; }
        public decimal DIAS_MES_PROCESO { set; get; }
        public decimal INTERES_PERIODO_PROCESO { set; get; }
        public decimal CRECUOTA { set; get; }
        public decimal TEA { set; get; }
        public decimal TCEA { set; get; }
        public decimal CREDFLAT { set; get; }
        public decimal TASFONDES { set; get; }
        public string FORMA_DESCUENTO { set; get; }
        public decimal CREMTONABO { set; get; }
        public string EMAIL_ASO { set; get; }
        public string ASOAPEPAT { set; get; }
        public string ASOAPEMAT { set; get; }
        public string ASONOMBRES { set; get; }
        public string ASOSEXO { set; get; }
        public string ASOCELSMS { set; get; }
        public string TIPDESEID { set; get; }
        public string USUARIO { set; get; }
        public string ASODIR { set; get; }
        public string ASOTIPID { set; get; }
        public string AUTDESCUENTO_MES { set; get; }
        public string AUTDESCUENTO_ANIO { set; get; }
        public string CRONOGRAMA_MES_INICIO { set; get; }
        public string CRONOGRAMA_ANIO_INICIO { set; get; }
        public string CRONOGRAMA_MES_FIN { set; get; }
        public string CRONOGRAMA_ANIO_FIN { set; get; }
        public string CF_CRONOGRAMA_MES_FIN { set; get; }
        public string CF_CRONOGRAMA_ANIO_FIN { set; get; }
        public string LUGAR_FECHA { set; get; }
        public string NOMBRE_USUARIO { set; get; }
        public string FECHA_HORA { set; get; }
        public string NRONABO { set; get; }
        public string PROVINCIA { set; get; }
        public string DISTRITO { set; get; }
        public string DEPARTAMENTO { set; get; }
        public string ASOEMAIL { set; get; }
        public string ASOTELF1 { set; get; }
        public string ASOTELF2 { set; get; }
        public byte[] FIRMADIG { set; get; }
        public string EMAIL_RESPONSABLE_ND { set; get; }
        public string NOMBRE_USUARIO_AUT { set; get; }
        public string TIPCREID { set; get; }
        public string NEGOCIO { set; get; }
        public string NUMAUTONP { set; get; }
        public string CODPENSION { set; get; }
        public decimal CREINTERES { set; get; }
        public string ASONCTA { set; get; }
        public string ASOTIPDES { set; get; }
        public byte[] FOTO { set; get; }
        public string TOKEN { set; get; }
        public string FECREG_FIRMA_BIO { set; get; }
        public string REGPENDES { set; get; }
        public string REGPENID { set; get; }

        public decimal AUTDSCTO_DSCTO_MENSUAL { set; get; }
        public decimal AUTDSCTO_CRENUMCUO { set; get; }
        public decimal AUTDSCTO_SALDO { set; get; }
        public string AUTDSCTO_FECHAINICIO { set; get; }
        public string AUTDSCTO_FECHAFIN { set; get; }
        public decimal? CODBIOFACIAL { set; get; }
        public string GG_NOMBRE { set; get; }
        public string GG_DNI { set; get; }
        public string PD_NOMBRE { set; get; }
        public string PD_DNI { set; get; }
        public string CHUBB_NOMBRE { set; get; }
        public string FECAUTCRE { set; get; }
        public decimal? TASINTTAR { set; get; }
        public byte[] FIRMA_DIG_GG { set; get; }
        public byte[] FIRMA_DIG_PD { set; get; }
        public byte[] FIRMA_DIG_CHUBB { set; get; }
        public decimal? CODCOMDEU { set; get; }
        public decimal? MONCOMDEU { set; get; }
        public string NROAUTONP { get; set; }
        public string NROSECONP { get; set; }
        public string CREFINIPAGDES { get; set; }
        public string CREFFINPAGDES { get; set; }
        public string ASOCCI { get; set; }
        public byte[] FIRMADIGN1 { set; get; }
        public byte[] FIRMADIGN3 { set; get; }
        /// <summary>
        /// TIPO DE CANAL (DB2ADMIN.CRE_TIPO_CANAL_MAE)
        /// 1 =	MÓVIL
        /// 2 = AGENCIA PRESENCIAL
        /// 3 = WEB
        /// 4 = APP
        /// 5 = TELEFÓNICO (SALIENTE)
        /// 6 = TELEFÓNICO (ENTRANTE)
        /// 7 = AGENCIA TELEFÓNICO
        /// 8 = CHATBOT WHATSAPP
        /// 9 = APP - DM MÓVIL
        /// </summary>
        public decimal? TIPOCANAL { set; get; }
        public string CF_INSTITUCION { set; get; }
        public decimal CF_IMPORTE { set; get; }
        public string CF_TIPO_PROGRAMA { set; get; }
        public string CF_NOMBRE_PROGRAMA {  get; set; }
        public decimal CRESDOACT {  set; get; }
        public string TIENE_CREANT_CONV { set; get; }
        public string TIENE_CREANT_FORM { set; get; }
        public string CF_ENTIDAD_ORIGEN { set; get; }
        public string ASOFECNAC { set; get; }
        public string TITULO_CONVENIO { set; get; }
    }
}