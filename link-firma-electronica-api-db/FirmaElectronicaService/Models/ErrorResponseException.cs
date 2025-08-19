using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace FirmaElectronicaService.Models
{
    public class ErrorResponseException : Exception
    {
        public ErrorResponseException() { }
        public ErrorResponseException(string message)
        : base(message) { }
    }
}