using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class EstadoCuentaEntity
    {
        public List<EstadoCuentaCabEntity> CABECERA { set; get; }
        public List<EstadoCuentaDetEntity> DETALLE { set; get; }
    }
}