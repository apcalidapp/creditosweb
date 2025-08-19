using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitalesService.Models
{
    public class RequestDocumentoRequisito
    {
        /// <summary>
        /// Nombre del archivo
        /// </summary>
        public string NOMBREFILE { set; get; }
        /// <summary>
        /// Tipo de documento - DB2ADMIN.CRE_DOC_REQ_EVAL_TIPO
        /// </summary>
        public string CODTIPDOC { set; get; }
        /// <summary>
        /// Código de asociado
        /// </summary>
        public string ASOID { set; get; }
        /// <summary>
        /// Número del crédito
        /// </summary>
        public string CREDID { set; get; }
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