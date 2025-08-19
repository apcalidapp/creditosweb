using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Web.Mvc;

namespace FirmaElectronicaService.Controllers
{
    public class NotFoundController : Controller
    {
        //
        // GET: /NotFound/
        public string Index()
        {
            return "<center><h1>404 - PÁGINA NO EXISTE</h1><br/><h5>DERRAMA MAGISTERIAL</h5></center>";
        }
	}
}