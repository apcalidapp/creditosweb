
using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class LiquidacionBeneficio
    {
        public List<LiquidacionCabecera> CABECERA;
        public List<LiquidacionDetalleBeneficio> DETALLE_BENEFICIO;
        public List<LiquidacionDetalleDevolucion> DETALLE_DEVOLUCIONES;
        public List<LiquidacionDetalleDescuentos> DETALLE_DESCUENTOS;
        public List<LiquidacionDetalleFormaPago>   DETALLE_FORMA_PAGO;
        public List<LiquidacionDetalleRetJudicial> DETALLE_RET_JUDICIAL;
        public List<LiquidacionDetalleObservacion> DETALLE_OBSERVACIONES;

    }
}


