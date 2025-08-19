using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitalesService.Models
{
    public class CuentaIndividual
    {
        public List<CuentaResultado> RESULTADO;
        public List<CuentaCabecera> CABECERA;
        public List<CuentaDetalle> DETALLE;
        public List<CuentaResulTotal> RESULTOTAL;
        public List<CuentaAportes> APORTES;
        public List<CuentaNoDescuento> NOAPORTES;
    }
}