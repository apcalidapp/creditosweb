using Org.BouncyCastle.Asn1.Ocsp;
using System.Collections.Specialized;
using System;
using System.Threading.Tasks;
using System.Web.Mvc;
using DocumentosDigitales.Models;
using System.Net;
using Newtonsoft.Json;
using System.Collections.Generic;
using System.Linq;
using System.IO;
using System.Text;

namespace DocumentosDigitales.Filter
{
    public class AuthorizationAttribute : ActionFilterAttribute
    {
        readonly log4net.ILog log = log4net.LogManager.GetLogger(
            System.Reflection.MethodBase.GetCurrentMethod().DeclaringType
        );
        public override void OnActionExecuting(ActionExecutingContext filterContext)
        {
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


            List<ContextRequestParamEntity> paramEntities = new List<ContextRequestParamEntity>();
            NameValueCollection parameters = req.Params;
            if (parameters != null)
            {
                foreach (string paramName in parameters.AllKeys)
                {
                    if (!Constantes.excludedParams.Contains(paramName))
                    {
                        string paramValue = parameters[paramName];
                        ContextRequestParamEntity paramEntity = new ContextRequestParamEntity()
                        {
                            PARAMNAME = paramName,
                            PARAMVALUE = paramValue
                        };
                        paramEntities.Add(paramEntity);
                    }
                }
            }
            using (var reader = new StreamReader(filterContext.HttpContext.Request.InputStream, Encoding.UTF8))
            {
                string requestBodyData = reader.ReadToEnd();
                if (requestBodyData != null && !requestBodyData.Trim().Equals(""))
                {
                    ContextRequestParamEntity paramEntity = new ContextRequestParamEntity()
                    {
                        PARAMNAME = "BODY",
                        PARAMVALUE = requestBodyData
                    };
                    paramEntities.Add(paramEntity);
                }
            }

            HttpContextRequestEntity requestEntity = new HttpContextRequestEntity()
            {
                AUTHORIZATION = auth,
                ORIGIN = origin,
                IP_REMOTO= ip_remoto,
                URL_EJECUTADO = url,
                PARAMETERS = paramEntities
            };

            Task.Run(() =>
            {
                log.Info(JsonConvert.SerializeObject(requestEntity, Formatting.Indented));
            });
        }
    }
}