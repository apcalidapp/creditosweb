using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Web.Mvc;

namespace FirmaElectronicaService.Controllers
{
    public class UnauthorizedController : Controller
    {
        //
        // GET: /Unauthorized/
        public string Index()
        {
            return "<center><h1>401 - PÁGINA NO AUTORIZADO</h1><br/><h5>DERRAMA MAGISTERIAL</h5></center>";
        }
	}
}