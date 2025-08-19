using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitalesService.Models
{
    public class CRE_DOC_REQ_EVAL
    {
        /// <summary>
        /// Código unico del documento - correlativo
        /// </summary>
        public decimal? CODDOC { set; get; }
        /// <summary>
        /// Nombre del archivo
        /// </summary>
        public string NOMARC { set; get; }
        /// <summary>
        /// Tipo de documento - DB2ADMIN.CRE_DOC_REQ_EVAL_TIPO
        /// </summary>
        public string CODTIPDOC { set; get; }
        /// <summary>
        /// Código de asociado
        /// </summary>
        public string ASOID { set; get; }
        /// <summary>
        /// Código de evaluación
        /// </summary>
        public string IDEVAL { set; get; }
        /// <summary>
        /// Bytes del archivo
        /// </summary>
        public byte[] ARCDATA { set; get; }
        /// <summary>
        /// Usuario de registro
        /// </summary>
        public string USUREG { set; get; }
    }
}