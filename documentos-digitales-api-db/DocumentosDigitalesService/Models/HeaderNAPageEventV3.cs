using iTextSharp.text.pdf;
using iTextSharp.text;
using System.Web;
using System;
using System.Collections.Generic;

namespace DocumentosDigitalesService.Models
{
    public class HeaderNAPageEventV3 : PdfPageEventHelper
    {
        Font font = FontFactory.GetFont("Helvetica", 8F, Font.NORMAL);
        Font font_bold = FontFactory.GetFont("Helvetica", 8F, Font.BOLD);
        PdfTemplate template;
        Image total;
        List<int> Paginas = new List<int>();

        private CuentaCabecera cabecera;

        public HeaderNAPageEventV3(CuentaCabecera cabecera)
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
            Paginas.Add(0);
            string fechaActual = DateTime.Now.ToString("dd/MM/yyyy");
            string horaActual = DateTime.Now.ToString("h:mm:ss tt");            
            try
            {
                BaseColor color = new BaseColor(0, 53, 153);
                Font font_titulo = FontFactory.GetFont("Helvetica", 11F, Font.BOLD, color);
                ILineDash solid_ci = new SolidLine();
                solid_ci.setColor(0, 53, 153);
                solid_ci.setLineaWidth(0.7f);
                
                //Cabecera de pagina
                PdfPTable table = new PdfPTable(5);
                table.SetWidths(new float[] { 1, 3, 3, 3, 3f });
                table.SetTotalWidth(new float[] { 25, 50, 400, 55, 110 });
                string thisApp = HttpContext.Current.Request.PhysicalApplicationPath.ToString();

                Image img = Image.GetInstance(thisApp + "/img/logodmdocumento.png");
                img.ScaleToFit(200, 33);

                PdfPCell cell = new PdfPCell(img);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.Colspan = 2;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("", font));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(fechaActual, font));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell.Colspan = 2;
                table.AddCell(cell);

                table.WriteSelectedRows(0, -1, 26, document.PageSize.Height - 15, writer.DirectContent);
                

                cell = new PdfPCell(new Phrase("                       DETALLE DE APORTES NO PAGADOS", font_titulo));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.Colspan = 3;
                table.AddCell(cell);                      

                cell = new PdfPCell(new Phrase(horaActual, font));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.Colspan = 2;
                table.AddCell(cell);

                table.WriteSelectedRows(0, -1, 26, document.PageSize.Height - 15, writer.DirectContent);

                cell = new PdfPCell(new Phrase("", font));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("", font_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("", font));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;                
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("Página " + writer.PageNumber.ToString() + "  de", font));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table.AddCell(cell);
               
                cell = new PdfPCell(total);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                table.WriteSelectedRows(0, -1, 26, document.PageSize.Height - 15, writer.DirectContent);

                cell = new PdfPCell(new Phrase("", font));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("DNI:", font_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(this.cabecera.ASODNI, font));
                cell.Border = PdfPCell.NO_BORDER;
                cell.Colspan = 3;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                //cell.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, solid_ci);
                table.AddCell(cell);

                table.WriteSelectedRows(0, -1, 26, document.PageSize.Height - 15, writer.DirectContent);

                cell = new PdfPCell(new Phrase("", font));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("ASOCIADO:", font_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(this.cabecera.ASOAPENOMDNI, font));
                cell.Border = PdfPCell.NO_BORDER;
                cell.Colspan = 3;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                //cell.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, solid_ci);
                table.AddCell(cell);

                table.WriteSelectedRows(0, -1, 26, document.PageSize.Height - 15, writer.DirectContent);
            }
            catch (Exception)
            {

            }
        }

        public override void OnCloseDocument(PdfWriter writer, Document document)
        {
            ColumnText.ShowTextAligned(template, Element.ALIGN_CENTER, new Phrase("" + writer.PageNumber, font), 2, 3, 0);
        }
    }
}