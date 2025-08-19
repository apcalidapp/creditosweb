using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class SolicitudEntity:Mensaje
    {
        public string ASOID { set; get; }
        public string CREDID { set; get; }
        public string IDEVAL { set; get; }
        public string FECEVAL { set; get; }
        public string ASOAPENOMDNI { set; get; }
        public string ASOFECNAC { set; get; }
        public string SEXO { set; get; }
        public string OFICINA { set; get; }
        public string ESTADOCIVIL { set; get; }
        public string ASODNI { set; get; }
        public string ASOCODMOD { set; get; }
        public string REGIMENPENSION { set; get; }
        public string TIPODOCENTE { set; get; }
        public string ASODIR { set; get; }
        public string DEPARTAMENTO { set; get; }
        public string PROVINCIA { set; get; }
        public string DISTRITO { set; get; }
        public string REFERENCIADOM { set; get; }
        public string CORREOENVIO { set; get; }
        public string CELULAR { set; get; }
        public string TELEFONO2 { set; get; }
        public string LABORALNOMBRE { set; get; }
        public string LABORALDIR { set; get; }
        public string DEPARTAMENTOLAB { set; get; }
        public string PROVINCIALAB { set; get; }
        public string DISTRITOLAB { set; get; }
        public string REFERENCIALAB { set; get; }
        public string CODMODLAB { set; get; }
        public string TELEFONOLAB { set; get; }
        public string UPRONOM { set; get; }
        public string UPAGONOM { set; get; }
        public string UGELNOM { set; get; }
        public decimal? INGRESOBRUTO { set; get; }
        public decimal? DESCUENTOS { set; get; }
        public decimal? INGRESOLIQUIDO { set; get; }
        public decimal? CUOTAMAXIMA { set; get; }
        public string TIPOCREDITO { set; get; }
        public string TIPODESEMBOLSO { set; get; }
        public decimal? MONTOSOL { set; get; }
        public int? NUMEROCUOTAS { set; get; }
        public string RESULTADO { set; get; }
        public string NOMBRESDNI { set; get; }
        public string FECHAHORAEVALUADOR { set; get; }
        public string USUARIOEVALUADOR { set; get; }
        public byte[] FIRMADIGN1 { set; get; }
        public byte[] FIRMADIGN3 { set; get; }

        public byte[] FOTO { get; set; }
        public string FECREG_FIRMA_BIO { get; set; }
        public decimal? TIPOCANAL { get; set; }
        public byte[] FIRMA_DIG_GG { get; set; }
        public string TOKEN { get; set; }
    }
}