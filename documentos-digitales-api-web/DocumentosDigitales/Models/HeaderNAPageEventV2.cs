using iTextSharp.text;
using iTextSharp.text.pdf;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class HeaderNAPageEventV2 : PdfPageEventHelper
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
            PdfPTable table = new PdfPTable(4);
            try
            {
                float[] x = { document.PageSize.Width - document.LeftMargin - document.RightMargin };
                table.SetWidths(new float[] { 3, 3 , 3 , 3f });
                table.SetTotalWidth(new float[] { 50, 375, 100, 40 });
                string thisApp = HttpContext.Current.Request.PhysicalApplicationPath.ToString();

                Image img = Image.GetInstance(thisApp + "/img/logodmdocumento.png");
                img.ScaleToFit(200, 33);

                PdfPCell cell_1 = new PdfPCell(img);
                cell_1.Border = PdfPCell.NO_BORDER;
                cell_1.HorizontalAlignment = Element.ALIGN_LEFT;
                table.AddCell(cell_1);

                PdfPCell cell_2 = new PdfPCell(new Phrase("", font));
                cell_2.Border = PdfPCell.NO_BORDER;
                cell_2.HorizontalAlignment = Element.ALIGN_RIGHT;
                table.AddCell(cell_2);

                cell_2 = new PdfPCell(new Phrase("Página " + writer.PageNumber.ToString() + "  de", font));
                cell_2.Border = PdfPCell.NO_BORDER;
                cell_2.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_2.VerticalAlignment = Element.ALIGN_MIDDLE;
                table.AddCell(cell_2);

                PdfPCell cell_3 = new PdfPCell(total);
                cell_3.Border = PdfPCell.NO_BORDER;
                cell_3.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_3.VerticalAlignment = Element.ALIGN_MIDDLE;
                table.AddCell(cell_3);               

                table.WriteSelectedRows(0, -1, 26, document.PageSize.Height - 15, writer.DirectContent);

            }
            catch (Exception ex)
            {

            }
        }

        public override void OnCloseDocument(PdfWriter writer, Document document)
        {
            ColumnText.ShowTextAligned(template, Element.ALIGN_CENTER, new Phrase(""+writer.PageNumber, font), 2, 3, 0);
        }
    }
}