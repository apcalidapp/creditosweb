namespace DocumentosDigitalesService.Models
{
    public class RequestAsoid
    {
        public string asoid { set; get; }
        /// <summary>
        /// S= GENERAR CUENTA INDIVIDUAL EN CADA TRIMESTRE CERRADO
        /// N= GENERAR CUENTA INDIVIDUAL AL CIERRE DEL MES A LA FECHA
        /// </summary>
        public string istrim { set; get; }
    }
}