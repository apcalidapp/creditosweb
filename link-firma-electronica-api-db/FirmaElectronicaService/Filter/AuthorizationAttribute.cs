using System.Threading.Tasks;
using System.Web.Mvc;

namespace FirmaElectronicaService.Filter
{
    public class AuthorizationAttribute : ActionFilterAttribute
    {
        readonly log4net.ILog log = log4net.LogManager.GetLogger(
            System.Reflection.MethodBase.GetCurrentMethod().DeclaringType
        );
        public override void OnActionExecuting(ActionExecutingContext filterContext)
        {
            bool skipAuthorization = filterContext.ActionDescriptor.IsDefined(typeof(AllowAnonymousAttribute), inherit: true) ||
                filterContext.ActionDescriptor.ControllerDescriptor.IsDefined(typeof(AllowAnonymousAttribute), inherit: true);

            var req = filterContext.HttpContext.Request;
            string auth = req.Headers["Authorization"];
            if (auth != null)
            {
                auth = auth.Replace("Bearer ", "");
            }
            string ip_remoto = req.ServerVariables["REMOTE_ADDR"];
            string url = null;
            if (req.Url != null)
                url = req.Url.ToString();
            string origin = req.Headers["Origin"];

            Task.Run(() =>
            {
                log.Info("Origin=" + origin + ", IP_REMOTO = " + ip_remoto + ", URL EJECUTADO = " + url + ", Authorization = " + auth);
            });
        }
    }
}