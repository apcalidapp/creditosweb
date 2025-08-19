using AfiliacionDerramaService.Models;
using FirmaElectronicaService.Filter;
using FirmaElectronicaService.Models;
using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Threading.Tasks;
using System.Web;
using System.Web.Mvc;

namespace FirmaElectronicaService.Controllers
{
    [Authorization]

    public class HomeController : Controller
    {
        readonly log4net.ILog log = log4net.LogManager.GetLogger(
          System.Reflection.MethodBase.GetCurrentMethod().DeclaringType
      );
        
        [HttpPost]
        public string obtenerToken(Token obj)
        {
            string json = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                DataBase db = new DataBase();
                DataTable dt = db.obtenerToken(obj);
                if (dt != null && dt.Rows.Count > 0)
                {
                    json = JsonConvert.SerializeObject(dt, Formatting.Indented);
                }
                else
                {
                    Mensaje mensaje = new Mensaje();
                    mensaje.ICONO = 0;
                    mensaje.MENSAJE = "No hay datos para mostrar";
                    json = JsonConvert.SerializeObject(dt, Formatting.Indented);
                }
            }
            catch (Exception ex)
            {
                string error = ex.Message.Replace("'", "").Replace("\n", "").Replace("\t", "").Replace("\r", "");
                Mensaje mensaje = new Mensaje();
                mensaje.ICONO = 0;
                mensaje.MENSAJE = error;               
                json = JsonConvert.SerializeObject(mensaje, Formatting.Indented);
            }
            return json;
        }

        [HttpPost]
        public string obtenerUrlService(Token obj)
        {
            string json = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                DataBase db = new DataBase();
                DataTable dt = db.obtenerUrlServicio(obj);
                if (dt != null && dt.Rows.Count > 0)
                {
                    json = JsonConvert.SerializeObject(dt, Formatting.Indented);
                }
                else
                {
                    List<Mensaje> listMsj = new List<Mensaje>();
                    Mensaje mensaje = new Mensaje();
                    mensaje.ICONO = 0;
                    mensaje.MENSAJE = "No hay datos para mostrar";
                    listMsj.Add(mensaje);
                    json = JsonConvert.SerializeObject(listMsj, Formatting.Indented);
                }
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                json = ExceptionUtil.ExceptionJsonList(ex);
            }
            return json;
        }

        [HttpPost]
        public string obtenerAsociado(Token obj)
        {
            string json = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                DataBase db = new DataBase();
                DataTable dt = db.obtenerAsociado(obj);
                if (dt != null && dt.Rows.Count > 0)
                {
                    json = JsonConvert.SerializeObject(dt, Formatting.Indented);
                }
                else
                {
                    Mensaje mensaje = new Mensaje();
                    mensaje.ICONO = 0;
                    mensaje.MENSAJE = "No hay datos para mostrar";
                    
                    json = JsonConvert.SerializeObject(dt, Formatting.Indented);
                }
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                json = ExceptionUtil.ExceptionJsonList(ex);
            }
            return json;
        }

        [HttpPost]
        public string obtenerAsociadoAPO201(Token obj)
        {
            string json = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                DataBase db = new DataBase();
                DataTable dt = db.obtenerAsociadoAPO201(obj);
                if (dt != null && dt.Rows.Count > 0)
                {
                    List<AsociadoResponse> list = dt.AsEnumerable().Select(row =>
                    new AsociadoResponse
                    {
                        ASODNI = row.Field<string>("ASODNI"),
                        ASOAPEPATDNI = row.Field<string>("ASOAPEPATDNI"),
                        ASOAPEMATDNI = row.Field<string>("ASOAPEMATDNI"),
                        ASONOMDNI = row.Field<string>("ASONOMDNI"),
                        ASOANIORESNOM = row.Field<string>("ASOANIORESNOM"),
                        DIRREG = row.Field<string>("DIRREG"),
                        UGEL = row.Field<string>("UGEL")
                    }).ToList();
                    json = JsonConvert.SerializeObject(dt, Formatting.Indented);
                }
                else
                {
                    Mensaje mensaje = new Mensaje();
                    mensaje.ICONO = 0;
                    mensaje.MENSAJE = "No hay datos para mostrar";                    
                    json = JsonConvert.SerializeObject(dt, Formatting.Indented);
                }
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                json = ExceptionUtil.ExceptionJsonList(ex);
            }
            return json;
        }

        [HttpPost]
        public string validaToken(Token obj)
        {
            string json = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                DataBase db = new DataBase();
                DataTable dt = db.validaToken(obj);
                if (dt != null && dt.Rows.Count > 0)
                {
                    json = JsonConvert.SerializeObject(dt, Formatting.Indented);
                }
                else
                {
                    List<Mensaje> listMsj = new List<Mensaje>();
                    Mensaje mensaje = new Mensaje();
                    mensaje.ICONO = 0;
                    mensaje.MENSAJE = "No hay datos para mostrar";
                    listMsj.Add(mensaje);
                    json = JsonConvert.SerializeObject(listMsj, Formatting.Indented);
                }
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);    
                json = ExceptionUtil.ExceptionJsonList(ex);
            }

            return json;
        }


        [HttpPost]
        public string validaDocuCre(Token obj)
        {
            string json = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                DataBase db = new DataBase();
                DataTable dt = db.validaDocuCre(obj);
                if (dt != null && dt.Rows.Count > 0)
                {
                    json = JsonConvert.SerializeObject(dt, Formatting.Indented);
                }
                else
                {
                    List<Mensaje> listMsj = new List<Mensaje>();
                    Mensaje mensaje = new Mensaje();
                    mensaje.ICONO = 0;
                    mensaje.MENSAJE = "No hay datos para mostrar";
                    listMsj.Add(mensaje);
                    json = JsonConvert.SerializeObject(listMsj, Formatting.Indented);
                }
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                json = ExceptionUtil.ExceptionJsonList(ex);
            }

            return json;
        }


        [HttpPost]
        public string ObtenerNroPeticionesToken(Token obj)
        {
            string json = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                DataBase db = new DataBase();
                DataTable dt = db.getNroPeticionesToken(obj);
                if (dt != null && dt.Rows.Count > 0)
                {
                    json = JsonConvert.SerializeObject(dt, Formatting.Indented);
                }
                else
                {
                    List<Mensaje> listMsj = new List<Mensaje>();
                    Mensaje mensaje = new Mensaje();
                    mensaje.ICONO = 0;
                    mensaje.MENSAJE = "No hay datos para mostrar";
                    listMsj.Add(mensaje);
                    json = JsonConvert.SerializeObject(listMsj, Formatting.Indented);
                }
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                json = ExceptionUtil.ExceptionJsonList(ex);
            }
            return json;
        }


        [HttpPost]
        public string ObtenerDatosToken(Token obj)
        {
            string json = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                DataBase db = new DataBase();
                DataTable dt = db.getDatosToken(obj);
                if (dt != null && dt.Rows.Count > 0)
                {
                    json = JsonConvert.SerializeObject(dt, Formatting.Indented);
                }
                else
                {
                    List<Mensaje> listMsj = new List<Mensaje>();
                    Mensaje mensaje = new Mensaje();
                    mensaje.ICONO = 0;
                    mensaje.MENSAJE = "No hay datos para mostrar";
                    listMsj.Add(mensaje);
                    json = JsonConvert.SerializeObject(listMsj, Formatting.Indented);
                }
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                json = ExceptionUtil.ExceptionJsonList(ex);
            }
            return json;
        }


        [HttpPost]
        public string grabaAuditoria(Acceso_Log obj)
        {
            string json = null;
            int resp = 0;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                DataBase db = new DataBase();
                resp = db.grabarauditoria(obj);
                if (resp > 0)
                {
                    Mensaje mensaje = new Mensaje();
                    mensaje.ICONO = 1;
                    mensaje.MENSAJE = "Se grabo auditoria correctamente.";
                    json = JsonConvert.SerializeObject(mensaje, Formatting.Indented);
                }
                else
                {
                     List<Mensaje> listMsj = new List<Mensaje>();
                    Mensaje mensaje = new Mensaje();
                    mensaje.ICONO = 0;
                    mensaje.MENSAJE = "No hay datos para mostrar";
                    listMsj.Add(mensaje);
                    json = JsonConvert.SerializeObject(listMsj, Formatting.Indented);                
                }
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                json = ExceptionUtil.ExceptionJsonList(ex);                
            }
            return json;
        }


        [HttpPost]
        public string ObtenerNroIntentos(Token obj)
        {
            string json = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                DataBase db = new DataBase();
                DataTable dt = db.getNroIntentos(obj);
                if (dt != null && dt.Rows.Count > 0)
                {
                    Mensaje mensaje = new Mensaje();
                    mensaje.ICONO = 1;
                    mensaje.INTENTO = (decimal)dt.Rows[0]["INTENTOS"];                    
                    json = JsonConvert.SerializeObject(mensaje, Formatting.Indented);
                }
                else
                {
                    List<Mensaje> listMsj = new List<Mensaje>();
                    Mensaje mensaje = new Mensaje();
                    mensaje.ICONO = 0;
                    mensaje.MENSAJE = "No hay datos para mostrar";
                    listMsj.Add(mensaje);
                    json = JsonConvert.SerializeObject(listMsj, Formatting.Indented);
                }
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                json = ExceptionUtil.ExceptionJsonList(ex); 
            }
            return json;
        }

        [HttpPost]
        public string ObtenerFirma(Token obj)
        {
            string json = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                DataBase db = new DataBase();
                DataTable dt = db.getFirma(obj);
                if (dt != null && dt.Rows.Count > 0)
                {
                    json = JsonConvert.SerializeObject(dt, Formatting.Indented);
                }
                else
                {
                    List<Mensaje> listMsj = new List<Mensaje>();
                    Mensaje mensaje = new Mensaje();
                    mensaje.ICONO = 0;
                    mensaje.MENSAJE = "No hay datos para mostrar";
                    listMsj.Add(mensaje);
                    json = JsonConvert.SerializeObject(listMsj, Formatting.Indented);
                }
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                json = ExceptionUtil.ExceptionJsonList(ex); 
            }
            return json;
        }


        [HttpPost]
        public string ObtenerDatosTokenDet(Token obj)
        {
            string json = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                DataBase db = new DataBase();
                DataTable dt = db.getDatosTokenDet(obj);
                if (dt != null && dt.Rows.Count > 0)
                {
                    json = JsonConvert.SerializeObject(dt, Formatting.Indented);
                }
                else
                {
                    List<Mensaje> listMsj = new List<Mensaje>();
                    Mensaje mensaje = new Mensaje();
                    mensaje.ICONO = 0;
                    mensaje.MENSAJE = "No hay datos para mostrar";
                    listMsj.Add(mensaje);
                    json = JsonConvert.SerializeObject(listMsj, Formatting.Indented);
                }
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                json = ExceptionUtil.ExceptionJsonList(ex); 
            }
            return json;
        }


        [HttpPost]
        public string ObtenerDatosTokenEstado(Token obj)
        {
            string json = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                DataBase db = new DataBase();
                DataTable dt = db.getDatosTokenEstado(obj);
                if (dt != null && dt.Rows.Count > 0)
                {
                    json = JsonConvert.SerializeObject(dt, Formatting.Indented);
                }
                else
                {
                    List<Mensaje> listMsj = new List<Mensaje>();
                    Mensaje mensaje = new Mensaje();
                    mensaje.ICONO = 0;
                    mensaje.MENSAJE = "No hay datos para mostrar";
                    listMsj.Add(mensaje);
                    json = JsonConvert.SerializeObject(listMsj, Formatting.Indented);
                }
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                json = ExceptionUtil.ExceptionJsonList(ex);   
            }
            return json;
        }


        [HttpPost]
        public string grabaPuntodeControl(Token obj)
        {
            string json = null;
            int resp = 0;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                DataBase db = new DataBase();
                resp = db.grabarPuntodeControl(obj);
                if (resp > 0)
                {
                    Mensaje mensaje = new Mensaje();
                    mensaje.ICONO = 1;
                    mensaje.MENSAJE = "Se grabo punto de control.";
                    json = JsonConvert.SerializeObject(mensaje, Formatting.Indented);
                }
                else
                {
                    Mensaje mensaje = new Mensaje();
                    mensaje.ICONO = 0;
                    mensaje.MENSAJE = "No se grabo punto de control";                    
                    json = JsonConvert.SerializeObject(mensaje, Formatting.Indented);
                }
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                json = ExceptionUtil.ExceptionJson(ex);   
            }
            return json; 
        }

        [HttpPost]
        public string actualizaToken(Token obj)
        {
            string json = null;
            int resp = 0;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                DataBase db = new DataBase();
                resp = db.actualizaToken(obj);
                if (resp > 0)
                {
                    Mensaje mensaje = new Mensaje();
                    mensaje.ICONO = 1;
                    mensaje.MENSAJE = "Se actualizo token";
                    json = JsonConvert.SerializeObject(mensaje, Formatting.Indented);
                }
                else
                {
                    Mensaje mensaje = new Mensaje();
                    mensaje.ICONO = 0;
                    mensaje.MENSAJE = "No se actualizo token";
                    json = JsonConvert.SerializeObject(mensaje, Formatting.Indented);
                }
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                json = ExceptionUtil.ExceptionJson(ex);
            }
            return json;
        }

        [HttpPost]
        public string actualizaTokenFinal(Token obj)
        {
            string json = null;
            int resp = 0;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                DataBase db = new DataBase();
                resp = db.actualizaTokenFinal(obj);
                if (resp > 0)
                {
                    Mensaje mensaje = new Mensaje();
                    mensaje.ICONO = 1;
                    mensaje.MENSAJE = "Se actualizo token";
                    json = JsonConvert.SerializeObject(mensaje, Formatting.Indented);
                }
                else
                {
                    Mensaje mensaje = new Mensaje();
                    mensaje.ICONO = 0;
                    mensaje.MENSAJE = "No se actualizo token";
                    json = JsonConvert.SerializeObject(mensaje, Formatting.Indented);
                }
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
                json = ExceptionUtil.ExceptionJson(ex);
            }
            return json;
        }

        [HttpPost]
        public string ObtenerTokenNroIntentos(Token obj)
        {
            string json = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                DataBase db = new DataBase();
                DataTable dt = db.getTokenNroIntentos(obj);
                if (dt != null && dt.Rows.Count > 0)
                {
                    Mensaje mensaje = new Mensaje();
                    mensaje.ICONO = 1;
                    mensaje.INTENTO = (decimal)dt.Rows[0]["INTENTOS"];
                    json = JsonConvert.SerializeObject(mensaje, Formatting.Indented);
                }
                else
                {
                    Mensaje mensaje = new Mensaje();
                    mensaje.ICONO = 0;
                    mensaje.INTENTO = 0;                    
                    json = JsonConvert.SerializeObject(mensaje, Formatting.Indented);
                }
            }
            catch (Exception ex)
            {
                string error = ex.Message.Replace("'", "").Replace("\n", "").Replace("\t", "").Replace("\r", "");
                Mensaje mensaje = new Mensaje();
                mensaje.ICONO = 0;
                mensaje.MENSAJE = error;
                
                json = JsonConvert.SerializeObject(mensaje, Formatting.Indented);
            }
            return json;
        }
    }
}