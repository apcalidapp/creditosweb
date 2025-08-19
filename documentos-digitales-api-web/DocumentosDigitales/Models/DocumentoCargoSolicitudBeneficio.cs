using iTextSharp.text.pdf;
using iTextSharp.text;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web;
using System.Web.Services.Description;
using System.Web.UI.WebControls.WebParts;

namespace DocumentosDigitales.Models
{
    public class DocumentoCargoSolicitudBeneficio
    {
        readonly log4net.ILog log = log4net.LogManager.GetLogger(
            System.Reflection.MethodBase.GetCurrentMethod().DeclaringType
        );
        public MemoryStream crearDocumento(SolicitudBeneficioEntity entity)
        {
            MemoryStream arrayOutputStream_o = new MemoryStream();
            Document document = new Document(PageSize.A4);
            try
            {

                LineDash solid = new SolidLine();
                solid.setLineaWidth(0.5f);

                LineDash solid_marco = new SolidLine();
                solid_marco.setLineaWidth(8);
                solid_marco.setColor(11, 121, 197);

                document.SetMargins(40, 40, 20, 20);
                PdfWriter writer = PdfWriter.GetInstance(document, arrayOutputStream_o);
                document.Open();

                Font font_titulo = FontFactory.GetFont(BaseFont.HELVETICA, 12F, Font.BOLD);
                Font font_texto = FontFactory.GetFont(BaseFont.HELVETICA, 11F, Font.NORMAL);
                Font font_texto_bold = FontFactory.GetFont(BaseFont.HELVETICA, 11F, Font.BOLD);
                Font font_texto_bold_9 = FontFactory.GetFont(BaseFont.HELVETICA, 9F, Font.BOLD);
                Font font_texto_9 = FontFactory.GetFont(BaseFont.HELVETICA, 9F, Font.NORMAL);
                Font font_texto_bold_8 = FontFactory.GetFont(BaseFont.HELVETICA, 8, Font.BOLD);
                Font font_texto_8 = FontFactory.GetFont(BaseFont.HELVETICA, 8F, Font.NORMAL);
                Font font_texto_9_white = FontFactory.GetFont(BaseFont.HELVETICA, 9F, BaseColor.WHITE);
                Font font_texto_10 = FontFactory.GetFont(BaseFont.HELVETICA, 10F, Font.NORMAL);
                Font font_small_bold = FontFactory.GetFont(BaseFont.HELVETICA, 5, Font.BOLD);

                Font font_texto_azul_9 = FontFactory.GetFont(BaseFont.HELVETICA, 9F, Font.NORMAL);
                font_texto_azul_9.SetColor(5, 99, 193);

                string texto = "";

                //logo
                string thisApp = HttpContext.Current.Request.PhysicalApplicationPath.ToString();
                Image imgLogo = Image.GetInstance(thisApp + "/img/logodm.png");
                imgLogo.ScaleToFit(160, 22);


                float[] columnWidthsL = { 1 };
                PdfPTable table = new PdfPTable(columnWidthsL);
                table.WidthPercentage = 100;
                table.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;
                table.SpacingBefore = 10;

                PdfPCell cell = new PdfPCell(imgLogo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.FixedHeight = 20;
                table.AddCell(cell);

                string tipo = "";
                string tipocargo = "";


                if (ObjectUtil.GetStringOrEmpty(entity.TIPSOL).Equals("I"))
                {
                    tipo = "INVALIDEZ";
                }
                if (ObjectUtil.GetStringOrEmpty(entity.TIPSOL).Equals("R"))
                {
                    if (ObjectUtil.GetStringOrEmpty(entity.CODTIPORETIRO).Equals("01")){
                        tipocargo = "POR LÍMITE DE EDAD AL 31/12";
                    }
                    if (ObjectUtil.GetStringOrEmpty(entity.CODTIPORETIRO).Equals("02"))
                    {
                        tipocargo = "OTROS RETIROS";
                    }

                    tipo = "RETIRO - " + tipocargo;
                }

                cell = new PdfPCell(new Phrase("CARGO DE RECEPCIÓN DE EXPEDIENTE DE BENEFICIO N° " + entity.NROCARGO, font_titulo));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.PaddingTop = 20;
                table.AddCell(cell);

                document.Add(table);

                float[] columnWidths_x = { 3, 1, 4 };
                table = new PdfPTable(columnWidths_x);
                table.WidthPercentage = 100;
                table.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;
                table.SpacingAfter = 10;
                table.SpacingBefore = 10;

                cell = new PdfPCell(new Phrase("Nombre del titular del expediente: ", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(ObjectUtil.GetStringOrEmpty(entity.ASOAPENOM), font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("DNI: ", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(ObjectUtil.GetStringOrEmpty(entity.ASODNI), font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("N° de celular: ", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(ObjectUtil.GetStringOrEmpty(entity.CELULAR), font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("Correo electrónico: ", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(ObjectUtil.GetStringOrEmpty(entity.CORREO), font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("Fecha y hora de recepción: ", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(ObjectUtil.GetStringOrEmpty(entity.FECHAHORAREG), font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("Usuario: ", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(ObjectUtil.GetStringOrEmpty(entity.CARGOUSUREC), font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("Oficina de origen: ", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(entity.CARGOOFIREC, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("Tipo de solicitud: ", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(tipo, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table.AddCell(cell);

                document.Add(table);

                float[] columnWidths = { 1 };
                table = new PdfPTable(columnWidths);
                table.WidthPercentage = 100;
                table.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;
                table.SpacingAfter = 10;

                Paragraph parrafo_adicional = new Paragraph("Estimado Maestro(a)", font_texto);
                cell = new PdfPCell(parrafo_adicional);
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.Border = PdfPCell.NO_BORDER;
                cell.PaddingBottom = 10;
                table.AddCell(cell);

                texto = "Hemos recibido su expediente de beneficios y actualizado sus datos de contacto, procederemos a realizar el trámite correspondiente y le estaremos enviando en los próximos días un mensaje de texto (SMS) o correo electrónico informándole la fecha de su pago (*).";
                cell = new PdfPCell(new Phrase(texto, font_texto));
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.Border = PdfPCell.NO_BORDER;
                cell.PaddingBottom = 10;
                table.AddCell(cell);

                texto = "Comprometidos con brindarle un servicio de calidad hemos implementado mejoras en nuestros procesos y nuevas tecnologías asegurando la atención del 100% de solicitudes tal como se ha realizado a lo largo de la trayectoria de Derrama Magisterial.";
                cell = new PdfPCell(new Phrase(texto, font_texto));
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.Border = PdfPCell.NO_BORDER;
                cell.PaddingBottom = 10;
                table.AddCell(cell);

                texto = "Al finalizar la atención de su solicitud le enviaremos mediante mensajes de texto (SMS) la confirmación de su pago (**) y una encuesta de satisfacción del servicio. Asimismo, a través del correo electrónico enviaremos la constancia de la liquidación de beneficios.";
                cell = new PdfPCell(new Phrase(texto, font_texto));
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.Border = PdfPCell.NO_BORDER;
                cell.PaddingBottom = 10;
                table.AddCell(cell);

                texto = "De existir observaciones en los documentos nos comunicaremos con usted al número de celular o correo electrónico brindado para su regularización.";
                cell = new PdfPCell(new Phrase(texto, font_texto));
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.Border = PdfPCell.NO_BORDER;
                cell.PaddingBottom = 10;
                table.AddCell(cell);

                texto = "Atte.\nUnidad Previsión Social.";
                cell = new PdfPCell(new Phrase(texto, font_texto));
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.Border = PdfPCell.NO_BORDER;
                cell.PaddingBottom = 15;
                table.AddCell(cell);

                texto = "(*) La fecha de pago puede variar en caso el trámite presente observaciones.";
                cell = new PdfPCell(new Phrase(texto, font_texto_8));
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.Border = PdfPCell.NO_BORDER;
                table.AddCell(cell);

                texto = "(**) Si usted cuenta con un crédito vigente, este será descontando en su totalidad en la liquidación de beneficios.";
                cell = new PdfPCell(new Phrase(texto, font_texto_8));
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.Border = PdfPCell.NO_BORDER;
                cell.PaddingBottom = 60;
                table.AddCell(cell);

                document.Add(table);

                float[] columnWidths_y = { 1, 2, 1 };
                table = new PdfPTable(columnWidths_y);
                table.WidthPercentage = 100;
                table.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;
                table.SpacingBefore = 20;

                cell = new PdfPCell();
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.Border = PdfPCell.NO_BORDER;
                table.AddCell(cell);

                cell = new PdfPCell();
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, solid);
                table.AddCell(cell);

                cell = new PdfPCell();
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.Border = PdfPCell.NO_BORDER;
                table.AddCell(cell);

                cell = new PdfPCell();
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.Border = PdfPCell.NO_BORDER;
                table.AddCell(cell);

                Paragraph parrafo = new Paragraph("Firma y sello del personal de DM\n", font_texto_9);
                parrafo.Add(new Chunk("Nota: Este documento debe ser entregado al docente.", font_texto_bold_9));

                cell = new PdfPCell(parrafo);
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.Border = PdfPCell.NO_BORDER;
                table.AddCell(cell);

                cell = new PdfPCell();
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.Border = PdfPCell.NO_BORDER;
                table.AddCell(cell);

                document.Add(table);

                float[] columnWidths_p = { 1, 1 };
                table = new PdfPTable(columnWidths_p);
                table.WidthPercentage = 100;
                table.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;
                table.SpacingBefore = 50;

                cell = new PdfPCell(new Phrase("Fecha y hora de impresión:" + ObjectUtil.GetStringOrEmpty(entity.FECHAHORAIMP), font_texto_9));
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.Border = PdfPCell.NO_BORDER;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("WhatsApp 01-2190220", font_texto_bold_9));
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.Border = PdfPCell.NO_BORDER;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("Usuario impresión:" + ObjectUtil.GetStringOrEmpty(entity.USUARIOIMP), font_texto_9));
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.Border = PdfPCell.NO_BORDER;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("consultasbeneficios@derrama.org.pe", font_texto_azul_9));
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.Border = PdfPCell.NO_BORDER;
                table.AddCell(cell);

                document.Add(table);

                document.Close();
            }
            catch (Exception ex)
            {
                log.Error(ex.Message);
                if (document != null)
                    document.Close();
            }
            return arrayOutputStream_o;
        }
    }
}