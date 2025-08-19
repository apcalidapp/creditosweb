namespace DocumentosDigitalesService.Models
{
    public class RequestCorreoDocumentosCredito
    {
        public string documentosKeysString { get; set; }
        public string NombreAnio { get; set; }
        public string ASOTIPID { get; set; }
        public string REGPENID { get; set; }
        public string REGPENDES { get; set; }
        public string ASOID { set; get; }
        public string CREDID { set; get; }
        public string EMAIL { set; get; }
    }
}