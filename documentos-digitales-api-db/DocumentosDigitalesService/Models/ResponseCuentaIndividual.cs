using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitalesService.Models
{
    public class ResponseCuentaIndividual: Mensaje
    {
        public decimal? resultado {  get; set; }
        public string mensaje { get; set; }
        public string data64 { get; set; }
    }
}