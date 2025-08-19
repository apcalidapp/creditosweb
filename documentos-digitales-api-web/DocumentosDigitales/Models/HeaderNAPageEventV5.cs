using iTextSharp.text.pdf;
using iTextSharp.text;
using System.Web;
using System;
using System.Collections.Generic;

namespace DocumentosDigitales.Models
{
    public class HeaderNAPageEventV5 : PdfPageEventHelper
    {
        Font font = FontFactory.GetFont("Helvetica", 8F, Font.NORMAL);
        Font font_bold = FontFactory.GetFont("Helvetica", 8F, Font.BOLD);
        PdfTemplate template;
        Image total;

        private PreCabecera cabecera;

        public HeaderNAPageEventV5(PreCabecera cabecera)
        {
            this.cabecera = cabecera;
        }

        public override void OnOpenDocument(PdfWriter writer, Document document)
        {
            template = writer.DirectContent.CreateTemplate(30, 16);
            try
            {
                total = Image.GetInstance(template);
            }
            catch (DocumentException de)
            {
                throw de;
            }
        }

        public override void OnStartPage(PdfWriter writer, Document document)
        {

        }
        public override void OnEndPage(PdfWriter writer, Document document)
        {
            string fechaActual = cabecera.FECHA;
            string horaActual = cabecera.HORA;
            try
            {
                BaseColor color = new BaseColor(0, 53, 153);
                Font font_titulo = FontFactory.GetFont("Helvetica", 11F, Font.BOLD, color);
                LineDash solid_ci = new SolidLine();
                solid_ci.setColor(0, 53, 153);
                solid_ci.setLineaWidth(0.7f);

                //Cabecera de pagina
                PdfPTable table = new PdfPTable(2);
                table.SetWidths(new float[] { 3, 3});
                table.SetTotalWidth(new float[] { 300, 250 });
                string thisApp = HttpContext.Current.Request.PhysicalApplicationPath.ToString();

                Image img = Image.GetInstance(thisApp + "/img/logodmdocumento.png");
                img.ScaleToFit(200, 35);

                PdfPCell cell = new PdfPCell(img);
                cell.Border = PdfPCell.NO_BORDER; 
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(cabecera.NUMEROBENEFICIO, font_bold));
                cell.Border = PdfPCell.NO_BORDER;
     
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                table.AddCell(cell);

                table.WriteSelectedRows(0, -1, 26, document.PageSize.Height - 15, writer.DirectContent);

                //--
                cell = new PdfPCell(new Phrase("", font_titulo));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(cabecera.BENEFDES, font_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                table.AddCell(cell);

                table.WriteSelectedRows(0, -1, 26, document.PageSize.Height - 15, writer.DirectContent);

                ////--
                cell = new PdfPCell(new Phrase("", font_titulo));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(cabecera.ORIGEN, font));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_LEFT;
                table.AddCell(cell);

                table.WriteSelectedRows(0, -1, 26, document.PageSize.Height - 15, writer.DirectContent);

                //--
                cell = new PdfPCell(new Phrase("", font_titulo));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("FECHA :"+ cabecera.FECHA, font));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_LEFT;
                table.AddCell(cell);

                table.WriteSelectedRows(0, -1, 26, document.PageSize.Height - 15, writer.DirectContent);
                //cell = new PdfPCell(new Phrase(":", font));
                //cell.Border = PdfPCell.NO_BORDER;
                //cell.HorizontalAlignment = Element.ALIGN_LEFT;
                //cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                //table.AddCell(cell);

                //cell = new PdfPCell(new Phrase(cabecera.FECHA, font_titulo));
                //cell.Border = PdfPCell.NO_BORDER;
                //cell.HorizontalAlignment = Element.ALIGN_LEFT;
                //cell.VerticalAlignment = Element.ALIGN_TOP;
                //table.AddCell(cell);

            }
            catch (Exception)
            {

            }
        }

        public override void OnCloseDocument(PdfWriter writer, Document document)
        {
            ColumnText.ShowTextAligned(template, Element.ALIGN_CENTER, new Phrase("" + writer.PageNumber, font), 4, 4, 0);
        }
    }
}