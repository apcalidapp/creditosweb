using iTextSharp.text.pdf;
using iTextSharp.text;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class ObjectUtil
    {
        public static string GetStringOrEmpty(object value)
        {
            return value != null ? value.ToString().Trim() : "";
        }
        public static string GetStringOrNull(object value)
        {
            return value != null && !GetStringOrEmpty(value).Equals("") ? value.ToString().Trim() : null;
        }
        public static decimal GetDecimal(object value)
        {
            string val = GetStringOrNull(value);
            decimal valueDecimal = 0;
            if (val != null && Decimal.TryParse(val, out valueDecimal))
                return valueDecimal;
            return 0;
        }
        public static decimal? GetDecimalOrNull(object value)
        {
            string val = GetStringOrNull(value);
            decimal valueDecimal = 0;
            if (val != null && Decimal.TryParse(val, out valueDecimal))
                return valueDecimal;
            else
                return null;
        }
        public static int GetInt(object value)
        {
            string val = GetStringOrNull(value);
            int valueInt = 0;
            if (val != null && int.TryParse(val, out valueInt))
                return valueInt;
            return 0;
        }
        public static int? GetIntOrNull(object value)
        {
            string val = GetStringOrNull(value);
            int valueInt = 0;
            if (val != null && int.TryParse(val, out valueInt))
                return valueInt;
            return null;
        }

        public static string getPlantillaGeneralHtml()
        {
            string html = "<table bgcolor='#E5E5E5' border='0' cellpadding='0' cellspacing='0' width='100%'>"
                    + "    <tr>"
                    + "        <td align='center'>"
                    + "            <div align='center'>"
                    + "                <table bgcolor='#ffffff' border='0' cellpadding='0' cellspacing='0' width='670'>"
                    + "                    <tr>"
                    + "                        <td align='center'>"
                    + "                            <div align='center'>"
                    + "                                <table border='0' cellpadding='0' cellspacing='0' width='93%'>"
                    + "                                    <tr><td><img src='http://web.derrama.org.pe/dm-movil/img/logderrama.png' height='60' width='350' alt='DERRAMA MAGISTERIAL' border='0'></td></tr>"
                    + "                                </table>"
                    + "                            </div>"
                    + "                        </td>"
                    + "                    </tr>"
                    + "                    <tr>"
                    + "                        <td align='center'>"
                    + "                            <div align='center'>"
                    + "                                <table border='0' cellpadding='0' cellspacing='0' width='90%'>"
                    + "                                    <tr>"
                    + "                                        <td height='20'></td>"
                    + "                                    </tr>"
                    + "                                    <tr>"
                    + "                                        <td>"
                    + "                                            <p align='justify' style='color:#666666; font-size:14px; font-family:Helvetica,Arial,sans-serif'>"
                    + "                                                Estimado profesor(a)  <b>[DOCENTE]</b>"
                    + "                                            </p>"
                    + "                                            <br />"
                    + "                                        </td>"
                    + "                                    </tr>"
                    + "                                    <tr>"
                    + "                                        <td align='justify'>"
                    + "                                            <span style='color: rgb(102, 102, 102); font-size: 14px; font-family: Helvetica, Arial, sans-serif, serif, EmojiFont;'>[MENSAJE]"
                    + "                                            </span>"
                    + "                                        </td>"
                    + "                                    </tr>"
                    + "                                </table>"
                    + "                            </div>"
                    + "                        </td>"
                    + "                    </tr>"
                    + "                    <tr>"
                    + "                        <td height='40'></td>"
                    + "                    </tr>"
                    + "                </table>"
                    + "            </div>"
                    + "        </td>"
                    + "    </tr>"
                    + "</table>";
            return html;
        }
        public static string getPlantillaCreditoHtml()
        {
            string html = "<table bgcolor='#E5E5E5' border='0' cellpadding='0' cellspacing='0' width='100%'>" +
            "<tr>" +
            "<td align='center'>" +
            "	<div align='center'>" +
            "		<table bgcolor='#ffffff' border='0' cellpadding='0' cellspacing='0' width='670'>" +
            "			<tr>" +
            "				<td align='center'>" +
            "					<div align='center'>" +
            "						<table border='0' cellpadding='0' cellspacing='0'  width='93%'>" +
            "							<tr><td><img src='http://web.derrama.org.pe/dm-movil/img/creditos.png' height='45px'  alt='DERRAMA MAGISTERIAL' border='0'></td></tr>" +
            "						</table>" +
            "					</div>" +
            "				</td>" +
            "			</tr>" +
            "			<tr>" +
            "				<td align='center'>" +
            "					<div align='center'>" +
            "						<table border='0' cellpadding='0' cellspacing='0' width='90%'>" +
            "							<tr>" +
            "								<td height='20'></td>" +
            "							</tr>" +
            "							<tr>" +
            "								<td>" +
            "									<p align='justify' style='font-size:14px; font-family:Helvetica,Arial,sans-serif'>" +
            "									<b>[DOCENTE]</b></p>" +
            "									<br/>" +
            "								</td>" +
            "							</tr>" +
            "							<tr>" +
            "								<td align='justify'>" +
            "									DM Cr&#233;ditos agradece tu preferencia, y te comunica que los documentos digitales generados por esta operaci&#243n fueron <strong>firmados con tu firma electr&#243nica</strong> a trav&#233;s del reconocimiento facial y se encuentran como archivo adjunto en el presente correo y estos documentos son:" +
            "                                   <ul><li>Hoja Resumen</li><li>Carta de Autorizaci&#243;n de Descuento</li><li>Contrato de Cr&#233;dito</li><li>Pagar&#233;</li></ul>" +
            "									<br/><br/>[TASA_PROMOCIONAL]" +
            "								</td>" +
            "							</tr>" +
            "						</table>" +
            "					</div>" +
            "				</td>" +
            "			</tr>" +
            "			<tr>" +
            "				<td height='20'></td>" +
            "			</tr>" +
            "			<tr>" +
            "				<td align='right'>" +
            "					<div style='padding:50px'>"+
			"					   <strong>DM Cr&#233;ditos</strong><br/>Canales Digitales<br/>"+
			"					   <img src='http://web.derrama.org.pe/dm-movil/img/logodm.png' width='283px' height='45px' alt='DERRAMA MAGISTERIAL' />"+
            "					</div>"+
            "				</td>" +
            "			</tr>" +
            "			<tr>" +
            "				<td height='20'></td>" +
            "			</tr>" +
            "			<tr>" +
            "				<td height='25'></td>" +
            "			</tr>" +
            "			<tr>" +
            "				<td height='20'></td>" +
            "			</tr>" +
            "		</table>" +
            "	</div>" +
            "</td>" +
            "</tr>" +
            "</table>";
            return html;
        }
        public static string getHtmlIntentosFallidos()
        {
            string html = "<table bgcolor='#E5E5E5' border='0' cellpadding='0' cellspacing='0' width='100%'>" +
"    <tr>" +
"        <td align='center'>" +
"            <div align='center'>" +
"                <table bgcolor='#ffffff' border='0' cellpadding='0' cellspacing='0' width='670'>" +
"                    <tr>" +
"                        <td align='center'>" +
"                            <div align='center'>" +
"                                <table border='0' cellpadding='0' cellspacing='0' width='93%'>" +
"                                    <tr><td><img src='http://web.derrama.org.pe/dm-movil/img/logderrama.png' height='60' width='350' alt='DERRAMA MAGISTERIAL' border='0'></td></tr>" +
"                                </table>" +
"                            </div>" +
"                        </td>" +
"                    </tr>" +
"                    <tr>" +
"                        <td align='center'>" +
"                            <div align='center'>" +
"                                <table border='0' cellpadding='2' cellspacing='2' width='90%'>" +
"                                    <tr>" +
"                                        <td height='20'></td>" +
"                                    </tr>" +
"                                    <tr>" +
"                                        <td>" +
"                                            <p align='justify' style='color:#666666; font-size:14px; font-family:Helvetica,Arial,sans-serif'>" +
"                                                Maestro(a). <b>[DOCENTE]</b>" +
"                                            </p>" +
"                                        </td>" +
"                                    </tr>" +
"                                    <tr>" +
"                                        <td>" +
"                                            <p align='justify' style='color:#666666; font-size:14px; font-family:Helvetica,Arial,sans-serif'>" +
"                                                [MENSAJE]" +
"                                            </p>" +
"                                        </td>" +
"                                    </tr>" +
"                                    <tr>" +
"                                        <td>" +
"                                            <p align='justify' style='color:#666666; font-size:14px; font-family:Helvetica,Arial,sans-serif'>" +
"                                                [MENSAJE2]" +
"                                            </p>" +
"                                        </td>" +
"                                    </tr>" +
"                                    <tr><td style='height:20px'</td></tr> " +
"                                    <tr>" +
"                                        <td>" +
"                                            <p align='justify' style='color:#666666; font-size:14px; font-family:Helvetica,Arial,sans-serif'>" +
"                                                Saludos cordiales." +
"                                            </p>" +
"                                        </td>" +
"                                    </tr>" +
"                                    <tr><td style='height:20px'</td></tr> " +
"                                    <tr>" +
"                                        <td align='left'>" +
"                                            <span style='color: rgb(102, 102, 102); font-size: 14px; font-family: Helvetica, Arial, sans-serif, serif, EmojiFont;'><b>Unidad de Previsión Social</b>" +
"                                            </span>" +
"                                        </td>" +
"                                    </tr>" +
"                                    <tr>" +
"                                        <td align='left'>" +
"                                            <span style='color:#666666; font-size: 14px; font-family: Helvetica, Arial, sans-serif, serif, EmojiFont;'><b>Derrama Magisterial</b>" +
"                                            </span>" +
"                                        </td>" +
"                                    </tr>" +
"                                </table>" +
"                            </div>" +
"                        </td>" +
"                    </tr>" +
"                    <tr>" +
"                        <td height='40'></td>" +
"                    </tr>" +
"                </table>" +
"            </div>" +
"        </td>" +
"    </tr>" +
"</table>";
            return html;
        }

        public static MemoryStream UnirPaginas(List<MemoryStream> streams)
        {
            Document document = null;
            PdfCopy writer = null;
            MemoryStream memStream = new MemoryStream();

            try
            {
                foreach (MemoryStream ms in streams)
                {
                    if (ms != null)
                    {
                        byte[] pdfBytes = ms.ToArray();
                        using (PdfReader reader = new PdfReader(pdfBytes))
                        {
                            int numberOfPages = reader.NumberOfPages;
                            if (document == null)
                            {
                                document = new Document(reader.GetPageSizeWithRotation(1));
                                writer = new PdfCopy(document, memStream);
                                document.Open();
                            }

                            for (int i = 1; i <= numberOfPages; i++)
                            {
                                PdfImportedPage page = writer.GetImportedPage(reader, i);
                                writer.AddPage(page);
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error merging PDFs: {ex.Message}"); //Log the error or handle it appropriately.
            }
            finally
            {
                if (document != null)
                {
                    document.Close();
                }
            }

            return memStream;
        }

        public static string NombreMes(string wwMes)
        {
            string[] meses = { "ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO",
                       "JULIO", "AGOSTO", "SETIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE" };

            int mes;
            if (int.TryParse(wwMes, out mes) && mes >= 1 && mes <= 12)
            {
                return meses[mes - 1];
            }
            else
            {
                return ""; 
            }
        }
    }
}