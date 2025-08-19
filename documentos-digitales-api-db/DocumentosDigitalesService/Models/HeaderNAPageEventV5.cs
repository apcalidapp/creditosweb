using iTextSharp.text.pdf;
using iTextSharp.text;
using System.Web;
using System;
using System.Collections.Generic;

namespace DocumentosDigitalesService.Models
{
    public class HeaderNAPageEventV5 : PdfPageEventHelper
    {
        Font font = FontFactory.GetFont("Helvetica", 8F, Font.NORMAL);
        Font font_bold = FontFactory.GetFont("Helvetica", 8F, Font.BOLD);
        PdfTemplate template;
        Image total;

        private PreCabecera cabecera;
        private Boolean esOrientacionHorizontal;

        public HeaderNAPageEventV5(PreCabecera cabecera, bool esOrientacionHorizontal = false)
        {
            this.cabecera = cabecera;
            this.esOrientacionHorizontal = esOrientacionHorizontal;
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
            string fechaActual = cabecera.FECHA;
            string horaActual = cabecera.HORA;
            
            PdfPTable table;

            if (esOrientacionHorizontal)
            {
                table = new PdfPTable(new float[] { 0.8f, 0.1f, 0.1f });
            }
            else {
                table = new PdfPTable(new float[] { 0.8f, 0.08f, 0.12f });
            }

            table.WidthPercentage = 100f;
            table.DefaultCell.UseAscender = true;
            table.DefaultCell.UseDescender = true;

            string thisApp = HttpContext.Current.Request.PhysicalApplicationPath.ToString();
            Image img = Image.GetInstance(thisApp + "/img/logodmdocumento.png");
            img.ScaleToFit(200, 33);

            PdfPCell cell = new PdfPCell(img);
            cell.Border = PdfPCell.NO_BORDER;
            cell.Rowspan = 3;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            table.AddCell(cell);

            cell = new PdfPCell(new Phrase("Fecha ", font));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_BOTTOM;
            table.AddCell(cell);

            cell = new PdfPCell(new Phrase(": " + fechaActual, font));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_BOTTOM;
            table.AddCell(cell);

            cell = new PdfPCell(new Phrase("Hora", font));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
            table.AddCell(cell);

            cell = new PdfPCell(new Phrase(": " + horaActual, font));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
            table.AddCell(cell);

            cell = new PdfPCell(new Phrase("Página", font));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
            table.AddCell(cell);

            cell = new PdfPCell(new Phrase(": " + writer.PageNumber.ToString(), font));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
            table.AddCell(cell);

            document.Add(table);

        }
        public override void OnEndPage(PdfWriter writer, Document document)
        {
            
        }

        public override void OnCloseDocument(PdfWriter writer, Document document)
        {
            ColumnText.ShowTextAligned(template, Element.ALIGN_CENTER, new Phrase("" + writer.PageNumber, font), 4, 4, 0);
        }
    }
}