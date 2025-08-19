namespace DocumentosDigitalesService.Models
{
    public class CronogramaEntity : Mensaje
    {
        public string ASOID { set; get; }
        public string CREDID { set; get; }
        public decimal CRECUOTA { set; get; }
        public string CREFVEN { set; get; }
        public decimal CREAMORT { set; get; }
        public decimal CREINTERES { set; get; }
        public decimal MONPACDESGRAV { set; get; }
        public decimal CREFLAT { set; get; }
        public decimal CREMTO { set; get; }
        public decimal INT_FIN_PAC_IP { set; get; }
    }
}