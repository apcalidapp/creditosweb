using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class ResponsePrevision
    {
        public List<PreCabecera> CABECERA;
        public List<PreCreditos> CREDITOS;
        public List<PreFonSol> FONSOL;
        public List<PreNivApo> NIVAPO;
        public List<PreDevApo> DEVAPO;
        public List<PreCCI> CCI;
    }
}