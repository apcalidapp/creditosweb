
namespace DocumentosDigitales.Models
{
    public class RequestCuentaIndividualLote
    {
        /// <summary>
        /// Lista de asoid separado por comas
        /// </summary>
        public string asoid { set; get; }
        /// <summary>
        /// S= GENERAR CUENTA INDIVIDUAL EN CADA TRIMESTRE CERRADO
        /// N= GENERAR CUENTA INDIVIDUAL AL CIERRE DEL MES A LA FECHA
        /// </summary>
        public string istrim { set; get; }
    }
}