using iTextSharp.text;
using iTextSharp.text.pdf;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class HeaderNAPageEvent : PdfPageEventHelper
    {
        Font font=FontFactory.GetFont("Helvetica",10F, Font.NORMAL);
        PdfTemplate template;
        Image total;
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
        public override void OnEndPage(PdfWriter writer, Document document)
        {
            PdfPTable table = new PdfPTable(3);
            try
            {
                float[] x = { document.PageSize.Width - document.LeftMargin - document.RightMargin };
                table.SetWidths(new float[] { 24, 24, 3.5f });
                table.SetTotalWidth(x);
                string thisApp = HttpContext.Current.Request.PhysicalApplicationPath.ToString();

                Image img = Image.GetInstance(thisApp + "/img/logodmdocumento.png");
                img.ScaleToFit(200, 33);

                PdfPCell cell_1 = new PdfPCell(img);
                cell_1.Border = PdfPCell.NO_BORDER;
                cell_1.HorizontalAlignment = Element.ALIGN_LEFT;
                table.AddCell(cell_1);

                PdfPCell cell_2 = new PdfPCell(new Phrase(string.Format("{Pág. %d de}", writer.PageNumber), font));
                cell_2.Border = PdfPCell.NO_BORDER;
                cell_2.HorizontalAlignment = Element.ALIGN_RIGHT;
                table.AddCell(cell_2);

                PdfPCell cell_3 = new PdfPCell(total);
                cell_3.Border = PdfPCell.NO_BORDER;
                cell_3.HorizontalAlignment = Element.ALIGN_CENTER;
                table.AddCell(cell_3);

                table.WriteSelectedRows(0, -1, 36, document.PageSize.Height - 10, writer.DirectContent);

            }
            catch (Exception ex)
            {

            }
        }

        public override void OnCloseDocument(PdfWriter writer, Document document)
        {
            ColumnText.ShowTextAligned(template, Element.ALIGN_CENTER, new Phrase(""+writer.PageNumber, font), 2, 4, 0);
        }
    }
}