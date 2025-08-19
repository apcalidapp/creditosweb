using FirmaElectronicaService.Filter;
using FirmaElectronicaService.Models;
using System.Threading.Tasks;
using System;
using System.Web.Mvc;
using Newtonsoft.Json;
using System.IO;
using System.Xml.Linq;
using iTextSharp.text;
using iTextSharp.text.pdf;
using System.Collections.Generic;
using System.Data;

namespace FirmaElectronicaService.Controllers
{
    [Authorization]
    public class DocumentosAfiliacionController : Controller
    {
        readonly log4net.ILog log = log4net.LogManager.GetLogger(
          System.Reflection.MethodBase.GetCurrentMethod().DeclaringType
        );

        private readonly DataBase db = new DataBase();
        // GET: DocumentosAfiliacion
        public ActionResult Index()
        {
            return View();
        }

        [HttpPost]
        public FileContentResult getDocumentosFirmados(GetDocumentosFirmadosRequest obj)
        {
            byte[] jsonarrayCADAPS = null;
            byte[] jsonarrayDECLA = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                jsonarrayCADAPS = db.getDocumentosFirmados(new GetDocumentosFirmados() { TOKEN = obj.TOKEN, NOMARC = "CADAPS" });
                jsonarrayDECLA = db.getDocumentosFirmados(new GetDocumentosFirmados() { TOKEN = obj.TOKEN, NOMARC = "DECLA" });

                if(jsonarrayCADAPS == null || jsonarrayDECLA == null) throw new Exception("Error al obtener los documentos firmados. " + (jsonarrayCADAPS == null ? "No se pudo obtener el CADAPS " : "") + (jsonarrayDECLA == null ? "No se pudo obtener la DECLA " : ""));

                MemoryStream msCADAPS = new MemoryStream(jsonarrayCADAPS);
                MemoryStream msDECLA = new MemoryStream(jsonarrayDECLA);

                List<MemoryStream> streams = new List<MemoryStream>();
                streams.Add(msCADAPS);
                streams.Add(msDECLA);

                MemoryStream memory_total = new MemoryStream();

                Document document = new Document(PageSize.A4);
                PdfCopy writer = new PdfCopy(document, memory_total);
                document.Open();

                foreach (MemoryStream stream in streams)
                {
                    PdfReader reader = new PdfReader(stream.ToArray());
                    int numberOfPages = reader.NumberOfPages;
                    PdfImportedPage page;
                    for (int i = 0; i < numberOfPages;)
                    {
                        ++i;
                        page = writer.GetImportedPage(reader, i);
                        writer.AddPage(page);
                    }
                }
                document.Close();

                return File(memory_total.ToArray(), "application/pdf", "Documentacion.pdf");
            }
            catch (Exception ex)
            {
                ExceptionUtil.GrabarError(ex);
            }

            return null;
        }

        [HttpPost]
        public string GetDocgesToken(getDocgesTokenRequest obj)
        {
            string json = null;
            try
            {
                Task.Run(() =>
                {
                    log.Info(JsonConvert.SerializeObject(obj, Formatting.Indented));
                });
                DataBase db = new DataBase();
                DataTable dt = db.getDocgesToken(obj);
                if (dt != null && dt.Rows.Count > 0)
                {
                    Mensaje mensaje = new Mensaje();
                    mensaje.ICONO = 1;
                    string CODGES = dt.Rows[0]["CODGES"].ToString();
                    mensaje.CODGES = int.Parse(CODGES);
                    json = JsonConvert.SerializeObject(mensaje, Formatting.Indented);
                }
                else
                {
                    Mensaje mensaje = new Mensaje();
                    mensaje.ICONO = 0;
                    mensaje.CODGES = 0;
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