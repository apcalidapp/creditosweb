using iTextSharp.text;
using iTextSharp.text.pdf;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class HeaderNAPageEventV3 : PdfPageEventHelper
    {
        Font font=FontFactory.GetFont("Helvetica",8F, Font.NORMAL);
        PdfTemplate template;
        Image total;
        public override void OnOpenDocument(PdfWriter writer, Document document)
        {
            template = writer.DirectContent.CreateTemplate(30, 14);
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
            try
            {
                PdfPTable table = new PdfPTable(2);
                float x = document.PageSize.Width  / 2;
                float y = document.PageSize.Height  - (document.PageSize.Height - 25);
                int page = 0;
                
                table.SetWidths(new float[] { 3 , 3f });
                table.SetTotalWidth(new float[] { 20, 20 });

                switch (writer.PageNumber)
                {
                    case 1:
                    case 2:
                    case 3:
                        page = 1;
                        break;
                    case 4:
                        page = 2;
                        break;
                    case 5:
                        page = 3;
                        break;
                    case 6:
                        page = 4;
                        break;
                    case 7:
                        page = 5;
                        break;
                    case 8:
                        page = 6;
                        break;
                    case 9:
                        page = 7;
                        break;
                    case 10:
                    case 11:
                    case 12:
                        page = 8;
                        break;
                }                

                PdfPCell cell = new PdfPCell(new Phrase(page+"/", font));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table.AddCell(cell);

                cell = new PdfPCell(total);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table.AddCell(cell);               

                table.WriteSelectedRows(0, -1, x, y, writer.DirectContent);

            }
            catch (Exception ex)
            {

            }
        }

        public override void OnCloseDocument(PdfWriter writer, Document document)
        {
            ColumnText.ShowTextAligned(template, Element.ALIGN_CENTER, new Phrase(""+8, font), 2, 3, 0);
            
        }

        public override void OnStartPage(PdfWriter writer, Document document)
        {
            Font font_titulo = new Font(FontFactory.GetFont("Verdana", 14).BaseFont, 14, Font.BOLDITALIC);
            Font font_titulo_bold = FontFactory.GetFont("Verdana", 14F, Font.BOLD);
            Font font_texto_11 = FontFactory.GetFont("Verdana", 11F, Font.BOLD);
            Font font_texto = FontFactory.GetFont("Verdana", 10F, Font.NORMAL);
            Font font_texto_bold = FontFactory.GetFont("Verdana", 10F, Font.BOLD);
            Font font_texto_cursiva = FontFactory.GetFont("italic", 10F, Font.ITALIC);
            Font font_texto_cursiva_9 = FontFactory.GetFont("Helvetica", 9F, Font.ITALIC);
            Font font_texto_firma = FontFactory.GetFont("Helvetica", 7F, Font.NORMAL);
            Font font_texto_firma_negrita = FontFactory.GetFont("Helvetica", 7F, Font.BOLD);
            Font font_texto_9 = FontFactory.GetFont("Helvetica", 9F, Font.NORMAL);
            Font font_Datos = FontFactory.GetFont("Helvetica", 9F, Font.NORMAL);
            Font font_Datos_bold = FontFactory.GetFont("Helvetica", 9F, Font.BOLD);
            Font font_Datos_Dir = FontFactory.GetFont("Helvetica", 7F, Font.NORMAL);

            LineDash solid = new SolidLine();
            solid.setLineaWidth(0.8f);

            float[] columnWidths = { 5f, 3f, 0.3f, 1.5f, 2.2f };
            PdfPTable table1 = new PdfPTable(columnWidths);
            table1.WidthPercentage = 100f;
            table1.DefaultCell.UseAscender = true;
            table1.DefaultCell.UseDescender = true;

            string thisApp = HttpContext.Current.Request.PhysicalApplicationPath.ToString();
            Image img = Image.GetInstance(thisApp + "/img/chubb.png");
            img.ScaleToFit(130, 28);

            //1 fila
            PdfPCell cell = new PdfPCell(img);
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.Rowspan = 4;
            table1.AddCell(cell);

            cell = new PdfPCell(new Phrase("Chubb Seguros Perú S.A.", font_Datos_Dir));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
            table1.AddCell(cell);

            cell = new PdfPCell(new Phrase(" ", font_Datos_Dir));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
            table1.AddCell(cell);

            cell = new PdfPCell(new Phrase("O (511) 417-5000", font_Datos_Dir));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
            table1.AddCell(cell);

            img = Image.GetInstance(thisApp + "/img/cafae-se.png");
            img.ScaleToFit(150, 25);
            cell = new PdfPCell(img);
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_RIGHT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.Rowspan = 4;
            table1.AddCell(cell);


            //2 fila  
            cell = new PdfPCell(new Phrase("Calle Amador Merino Reyna 267, Of.402", font_Datos_Dir));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
            table1.AddCell(cell);

            cell = new PdfPCell(new Phrase(" ", font_Datos_Dir));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
            table1.AddCell(cell);

            cell = new PdfPCell(new Phrase("www.chubb.com/pe", font_Datos_Dir));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
            table1.AddCell(cell);


            //3 fila
            cell = new PdfPCell(new Phrase("San Isidro – Lima 27", font_Datos_Dir));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
            table1.AddCell(cell);

            cell = new PdfPCell(new Phrase(" ", font_Datos_Dir));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
            table1.AddCell(cell);

            cell = new PdfPCell(new Phrase(" ", font_Datos_Dir));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
            table1.AddCell(cell);


            //4 fila
            cell = new PdfPCell(new Phrase("Perú", font_Datos_Dir));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
            table1.AddCell(cell);

            cell = new PdfPCell(new Phrase(" ", font_Datos_Dir));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
            table1.AddCell(cell);

            cell = new PdfPCell(new Phrase(" ", font_Datos_Dir));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
            table1.AddCell(cell);

            document.Add(table1);
            
        }
    }
}