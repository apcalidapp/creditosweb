using iTextSharp.text;
using iTextSharp.text.pdf;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class DocumentoAutorizacionDescuentoCEyONP
    {
        public MemoryStream crearAutorizacionPdf(CreditoEntity credito, string prestacion, bool facial = false)
        {
            MemoryStream arrayOutputStream_o = new MemoryStream();
            Document document = new Document(PageSize.A4);
            try
            {
                LineDash solid = new SolidLine();
                solid.setLineaWidth(0.5f);

                //document.SetMargins(20, 20, 10, 10);
                PdfWriter writer = PdfWriter.GetInstance(document, arrayOutputStream_o);               
                document.Open();

                Font font_titulo_blanco = FontFactory.GetFont("Helvetica", 12F, Font.BOLDITALIC, BaseColor.WHITE);
                Font font_texto = FontFactory.GetFont("Helvetica", 11F, Font.NORMAL);
                Font font_texto_7 = FontFactory.GetFont("Helvetica", 7F, Font.GetStyleValue("oblique"));
                Font font_texto_bold = FontFactory.GetFont("Helvetica", 11F, Font.BOLD);
                Font font_texto_9 = FontFactory.GetFont("Helvetica", 9F, Font.NORMAL);
                Font font_texto_9_blanco = FontFactory.GetFont("Helvetica", 9F, Font.NORMAL, BaseColor.WHITE);
                Font font_texto_8 = FontFactory.GetFont("Helvetica", 8F, Font.NORMAL);
                Font font_texto_8_bold = FontFactory.GetFont("Helvetica", 8F, Font.BOLD);
                Font font_texto_firma = FontFactory.GetFont("Helvetica", 7F, Font.NORMAL);
                Font font_texto_firma_negrita = FontFactory.GetFont("Helvetica", 7F, Font.BOLD);

                int cell_padding = 3;
                string texto = "";

                //logo onp y texto
                float[] columnWidths_sup = { 2, 10 };
                PdfPTable table_sup = new PdfPTable(columnWidths_sup);
                table_sup.WidthPercentage = 100f;
                table_sup.DefaultCell.UseAscender = true;
                table_sup.DefaultCell.UseDescender = true;
                table_sup.HorizontalAlignment = Element.ALIGN_CENTER;

                string thisApp = HttpContext.Current.Request.PhysicalApplicationPath.ToString();
                Image imgLogo = Image.GetInstance(thisApp + "/img/logoonp.png");
                imgLogo.ScaleToFit(160, 40);

                PdfPCell cell = new PdfPCell(imgLogo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_sup.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;                
                table_sup.AddCell(cell);
                document.Add(table_sup);

                //NOMBRE AL ANIO
                float[] columnWidths_sup1 = { 1 };
                PdfPTable table_sup1 = new PdfPTable(columnWidths_sup1);
                table_sup1.WidthPercentage = 100f;
                table_sup1.DefaultCell.UseAscender = true;
                table_sup1.DefaultCell.UseDescender = true;
                table_sup1.HorizontalAlignment = Element.ALIGN_CENTER;
                table_sup1.SpacingAfter = 10;
                table_sup1.SpacingBefore = 10;

                string nombreAnio = DocumentacionUtil.getNombreAnio();

                cell = new PdfPCell(new Phrase(nombreAnio, font_texto_8_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_sup1.AddCell(cell);
                document.Add(table_sup1);

                //titulo
                float[] columnWidths_t = { 1 };
                PdfPTable table_t = new PdfPTable(columnWidths_t);
                table_t.WidthPercentage = 100f;
                table_t.DefaultCell.UseAscender = true;
                table_t.DefaultCell.UseDescender = true;
                table_t.HorizontalAlignment = Element.ALIGN_CENTER;
                table_t.SpacingAfter = 5;

                cell = new PdfPCell(new Paragraph("Autorización de Descuento", font_titulo_blanco));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(128,128,128);
                cell.FixedHeight = 30;
                table_t.AddCell(cell);
                document.Add(table_t);

          
                float[] columnWidths = { 3, 9 };
                PdfPTable table = new PdfPTable(columnWidths);
                table.WidthPercentage = 100f;
                table.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;
                table.HorizontalAlignment = Element.ALIGN_RIGHT;
                table.SpacingAfter = 5;

                cell = new PdfPCell(new Phrase("Nro de Autorización:", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.PaddingTop = cell_padding;
                cell.PaddingBottom = cell_padding;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(credito.NROAUTONP, font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.PaddingTop = cell_padding;
                cell.PaddingBottom = cell_padding;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("Fecha de Autorización:", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.PaddingTop = cell_padding;
                cell.PaddingBottom = cell_padding;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(credito.CREFOTORG, font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.PaddingTop = cell_padding;
                cell.PaddingBottom = cell_padding;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("Código de Pensionista:", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.BackgroundColor = new BaseColor(242, 242, 242);
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.PaddingTop = cell_padding;
                cell.PaddingBottom = cell_padding;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(credito.CODPENSION, font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.PaddingTop = cell_padding;
                cell.PaddingBottom = cell_padding;
                cell.BackgroundColor = new BaseColor(242, 242, 242);
                table.AddCell(cell);

                document.Add(table);

                var phrase = new Phrase();
                phrase.Add(new Chunk("Yo, ", font_texto_8));
                phrase.Add(new Chunk(credito.ASOAPENOM, font_texto_8_bold));
                phrase.Add(new Chunk(" identificada/o con D.N.I. Nº ", font_texto_8));
                phrase.Add(new Chunk(credito.ASODNI, font_texto_8_bold));
                phrase.Add(new Chunk(", autorizo de manera expresa a la ONP para que a través de la Planilla Única de Pagos de Pensiones se descuente de mis pensiones "+
                    "mensuales, el compromiso adquirido con la entidad regulada por el Decreto Supremo Nº 010-2014-EF, según el siguiente detalle:", font_texto_8));

                Paragraph parrafo = new Paragraph(phrase);
                parrafo.Leading = 10;
                parrafo.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo.SpacingAfter = 10;
                    
                document.Add(parrafo);

                                
                float[] columnWidths_1 = { 1 };
                PdfPTable table_1 = new PdfPTable(columnWidths_1);
                table_1.WidthPercentage = 100f;
                table_1.DefaultCell.UseAscender = true;
                table_1.DefaultCell.UseDescender = true;
                table_1.HorizontalAlignment = Element.ALIGN_CENTER;
                table_1.SpacingAfter =5; 

                cell = new PdfPCell(new Paragraph("1. DATOS DEL PENSIONISTA QUE AUTORIZA", font_texto_8_bold));
                cell.Border = PdfPCell.BOTTOM_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(217,217,217);
                cell.FixedHeight = 20;
                table_1.AddCell(cell);
                document.Add(table_1);


                //float[] columnWidth1_1 = { 4, 8 };
                float[] columnWidth1_1 = { .3F, .3F, .15F,.25F };
                PdfPTable table_1_1 = new PdfPTable(columnWidth1_1);
                table_1_1.WidthPercentage = 100f;
                table_1_1.DefaultCell.UseAscender = true;
                table_1_1.DefaultCell.UseDescender = true;
                table_1_1.HorizontalAlignment = Element.ALIGN_CENTER;
                table_1_1.SpacingAfter = 10; 

                cell = new PdfPCell(new Phrase("Régimen:", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_1_1.AddCell(cell);

                String regimen = credito.REGPENID.Equals("02") ? credito.REGPENDES : "Pensiones por Encargo";

                cell = new PdfPCell(new Phrase(regimen, font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                table_1_1.AddCell(cell);


                cell = new PdfPCell(new Phrase((credito.REGPENID.Equals("04")?"Entidad":""), font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_1_1.AddCell(cell);

                cell = new PdfPCell(new Phrase((credito.REGPENID.Equals("04") ? "MINISTERIO DE EDUCACIÓN" : ""), font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_1_1.AddCell(cell);

                String tipoPension = prestacion;

                cell = new PdfPCell(new Phrase("Tipo de Pensión por derecho propio:", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_1_1.AddCell(cell);

                cell = new PdfPCell(new Phrase(tipoPension, font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                table_1_1.AddCell(cell);

                cell = new PdfPCell(new Phrase("", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_1_1.AddCell(cell);

                cell = new PdfPCell(new Phrase("", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_1_1.AddCell(cell);

                document.Add(table_1_1);

                float[] columnWidths_2 = { 1 };
                PdfPTable table_2 = new PdfPTable(columnWidths_1);
                table_2.WidthPercentage = 100f;
                table_2.DefaultCell.UseAscender = true;
                table_2.DefaultCell.UseDescender = true;
                table_2.HorizontalAlignment = Element.ALIGN_CENTER;
                table_2.SpacingAfter = 5; 


                cell = new PdfPCell(new Paragraph("2. DATOS DE LA INSTITUCIÓN CON LA CUAL EL PENSIONISTA ASUME EL COMPROMISO", font_texto_8_bold));
                cell.Border = PdfPCell.BOTTOM_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(217, 217, 217);
                cell.FixedHeight = 20;
                table_2.AddCell(cell);
                document.Add(table_2);


                float[] columnWidth2_2 = { 3, 3, 0.5f, 2, 3 };
                PdfPTable table_2_2 = new PdfPTable(columnWidth2_2);
                table_2_2.WidthPercentage = 100f;
                table_2_2.DefaultCell.UseAscender = true;
                table_2_2.DefaultCell.UseDescender = true;
                table_2_2.HorizontalAlignment = Element.ALIGN_CENTER;
                table_2_2.SpacingAfter = 10;                


                cell = new PdfPCell(new Phrase("Razón Social:", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_2_2.AddCell(cell);

                cell = new PdfPCell(new Phrase("Derrama Magisterial", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                table_2_2.AddCell(cell);

                cell = new PdfPCell(new Phrase("", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_2_2.AddCell(cell);

                cell = new PdfPCell(new Phrase("RUC:", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_2_2.AddCell(cell);

                cell = new PdfPCell(new Phrase("20136424867", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                table_2_2.AddCell(cell);

                cell = new PdfPCell(new Phrase("Tipo:", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_2_2.AddCell(cell);

                cell = new PdfPCell(new Phrase("Fondo de Bienestar", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_2_2.AddCell(cell);

                cell = new PdfPCell(new Phrase("", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_2_2.AddCell(cell);

                cell = new PdfPCell(new Phrase("", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_2_2.AddCell(cell);


                cell = new PdfPCell(new Phrase("", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_2_2.AddCell(cell);

                document.Add(table_2_2);

                parrafo = new Paragraph("En caso de ser Fondo de Bienestar, marcar el concepto de atención:", font_texto_8);
                parrafo.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo.SpacingAfter = 20;

                document.Add(parrafo);

                //solid cuadrado
                float[] columnWidths_solid = { 1 };
                PdfPTable table_solid = new PdfPTable(columnWidths_solid);
                table_solid.WidthPercentage = 100f; ;
                table_solid.DefaultCell.UseAscender = true;
                table_solid.DefaultCell.UseDescender = true;

                cell = new PdfPCell(new Phrase("X", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                table_solid.AddCell(cell);


                float[] columnWidths_solid_vacio = { 1 };
                PdfPTable table_solid_vacio = new PdfPTable(columnWidths_solid_vacio);
                table_solid_vacio.WidthPercentage = 100f; ;
                table_solid_vacio.DefaultCell.UseAscender = true;
                table_solid_vacio.DefaultCell.UseDescender = true;
                
                cell = new PdfPCell(new Phrase(" ", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                table_solid_vacio.AddCell(cell);


                float[] columnWidth2_3 = { 0.2f, 1.3f,0.5f, 0.2f, 1.3f,0.5f, 0.2f, 1.3f ,0.5f, 0.2f, 1.3f};
                PdfPTable table_2_3 = new PdfPTable(columnWidth2_3);
                table_2_3.WidthPercentage = 100f;
                table_2_3.DefaultCell.UseAscender = true;
                table_2_3.DefaultCell.UseDescender = true;
                table_2_3.HorizontalAlignment = Element.ALIGN_CENTER;
                table_2_3.SpacingAfter = 10;                

                cell = new PdfPCell(table_solid);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table_2_3.AddCell(cell);

                cell = new PdfPCell(new Phrase("Alimentación", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.PaddingLeft = cell_padding;
                table_2_3.AddCell(cell);

                cell = new PdfPCell(new Phrase("", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_2_3.AddCell(cell);

                cell = new PdfPCell(table_solid_vacio);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_2_3.AddCell(cell);

                cell = new PdfPCell(new Phrase("Salud", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.PaddingLeft = cell_padding;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                table_2_3.AddCell(cell);

                cell = new PdfPCell(new Phrase("", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_2_3.AddCell(cell);

                cell = new PdfPCell(table_solid_vacio);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_2_3.AddCell(cell);

                cell = new PdfPCell(new Phrase("Educación", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.PaddingLeft = cell_padding;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_2_3.AddCell(cell);

                cell = new PdfPCell(new Phrase("", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_2_3.AddCell(cell);

                cell = new PdfPCell(table_solid_vacio);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_2_3.AddCell(cell);

                cell = new PdfPCell(new Phrase("Vivienda", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.PaddingLeft = cell_padding;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_2_3.AddCell(cell);

                cell = new PdfPCell(new Phrase("", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.FixedHeight = 5;
                table_2_3.AddCell(cell);

                cell = new PdfPCell(new Phrase("", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                table_2_3.AddCell(cell);

                cell = new PdfPCell(new Phrase("", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_2_3.AddCell(cell);

                cell = new PdfPCell(new Phrase("", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_2_3.AddCell(cell);

                cell = new PdfPCell(new Phrase("", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                table_2_3.AddCell(cell);

                cell = new PdfPCell(new Phrase("", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_2_3.AddCell(cell);

                cell = new PdfPCell(new Phrase("", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_2_3.AddCell(cell);

                cell = new PdfPCell(new Phrase("", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_2_3.AddCell(cell);

                cell = new PdfPCell(new Phrase("", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_2_3.AddCell(cell);

                cell = new PdfPCell(new Phrase("", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_2_3.AddCell(cell);

                cell = new PdfPCell(new Phrase("", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_2_3.AddCell(cell);

                cell = new PdfPCell(table_solid_vacio );
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table_2_3.AddCell(cell);

                cell = new PdfPCell(new Phrase("Esparcimiento", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.PaddingLeft = cell_padding;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                table_2_3.AddCell(cell);

                cell = new PdfPCell(new Phrase("", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_2_3.AddCell(cell);

                cell = new PdfPCell(table_solid_vacio);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_2_3.AddCell(cell);

                cell = new PdfPCell(new Phrase("Sepelio", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.PaddingLeft = cell_padding;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                table_2_3.AddCell(cell);

                cell = new PdfPCell(new Phrase("", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_2_3.AddCell(cell);

                cell = new PdfPCell(new Phrase("", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_2_3.AddCell(cell);

                cell = new PdfPCell(new Phrase("", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_2_3.AddCell(cell);

                cell = new PdfPCell(new Phrase("", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_2_3.AddCell(cell);

                cell = new PdfPCell(new Phrase("", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_2_3.AddCell(cell);

                cell = new PdfPCell(new Phrase("", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table_2_3.AddCell(cell);

                document.Add(table_2_3);


                float[] columnWidths_3 = { 1 };
                PdfPTable table_3 = new PdfPTable(columnWidths_3);
                table_3.WidthPercentage = 100f;
                table_3.DefaultCell.UseAscender = true;
                table_3.DefaultCell.UseDescender = true;
                table_3.HorizontalAlignment = Element.ALIGN_CENTER;
                table_3.SpacingAfter = 10;


                cell = new PdfPCell(new Paragraph("3. DETALLE DEL INICIO, FIN Y MONTO DE DESCUENTO", font_texto_8_bold));
                cell.Border = PdfPCell.BOTTOM_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(217, 217, 217);
                cell.FixedHeight = 20;
                table_3.AddCell(cell);
                document.Add(table_3);

                float[] columnWidths3_1 = { 3, 9 };
                PdfPTable table3_1 = new PdfPTable(columnWidths3_1);
                table3_1.WidthPercentage = 100f;
                table3_1.DefaultCell.UseAscender = true;
                table3_1.DefaultCell.UseDescender = true;
                table3_1.HorizontalAlignment = Element.ALIGN_RIGHT;
                table3_1.SpacingAfter = 10;

                cell = new PdfPCell(new Phrase("Inicio:", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.PaddingTop = cell_padding;
                cell.PaddingBottom = cell_padding;
                table3_1.AddCell(cell);

                cell = new PdfPCell(new Phrase(credito.CREFINIPAGDES, font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.PaddingTop = cell_padding;
                cell.PaddingBottom = cell_padding;
                table3_1.AddCell(cell);

                cell = new PdfPCell(new Phrase("Término:", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.PaddingTop = cell_padding;
                cell.PaddingBottom = cell_padding;
                table3_1.AddCell(cell);

                cell = new PdfPCell(new Phrase(credito.CREFFINPAGDES, font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.PaddingTop = cell_padding;
                cell.PaddingBottom = cell_padding;
                table3_1.AddCell(cell);

                cell = new PdfPCell(new Phrase("Descuento Mensual S/:", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.BackgroundColor = new BaseColor(242, 242, 242);
                cell.PaddingTop = cell_padding;
                cell.PaddingBottom = cell_padding;
                table3_1.AddCell(cell);

                string descuentoMensual = string.Format("{0:#,##0.00}", credito.AUTDSCTO_DSCTO_MENSUAL);
                cell = new PdfPCell(new Phrase(descuentoMensual, font_texto_8));
                cell.BackgroundColor = new BaseColor(242, 242, 242);
                cell.PaddingTop = cell_padding;
                cell.PaddingBottom = cell_padding;
                cell.Border = PdfPCell.NO_BORDER;
                table3_1.AddCell(cell);

                document.Add(table3_1);

                parrafo = new Paragraph("En caso de resultar falsa la información que declaro, me someto a las disposiciones sobre el delito de Falsedad Genérica, tipificado en el artículo 438 del Código Penal.\nAsimismo, acepto que cualquier solicitud, reclamo o información sobre mis descuentos los solicitaré directamente a DERRAMA MAGISTERIAL y no a la ONP.", font_texto_8);
                parrafo.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo.SpacingAfter = 10;

                document.Add(parrafo);

                parrafo = new Paragraph("Atentamente,", font_texto_8);
                parrafo.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo.SpacingAfter = 30;

                document.Add(parrafo);


                if (!facial)
                {
                    float[] columnWidthsAux = { 2.5f, 0.5f, 2.5f, 0.5f, 1.5f, 4.5f };
                    PdfPTable table_aux = new PdfPTable(columnWidthsAux);
                    table_aux.WidthPercentage = 100f; ;
                    table_aux.DefaultCell.UseAscender = true;
                    table_aux.DefaultCell.UseDescender = true;

                    cell = new PdfPCell();
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, null, null, solid);
                    cell.FixedHeight = 100;
                    table_aux.AddCell(cell);

                    cell = new PdfPCell(new Phrase("", font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    table_aux.AddCell(cell);

                    cell = new PdfPCell();
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, null, null, solid);
                    cell.FixedHeight = 100;
                    table_aux.AddCell(cell);

                    cell = new PdfPCell(new Phrase("", font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    table_aux.AddCell(cell);

                    cell = new PdfPCell(new Phrase("", font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    table_aux.AddCell(cell);

                    cell = new PdfPCell(new Phrase("", font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    table_aux.AddCell(cell);



                    cell = new PdfPCell(new Phrase("Firma del Pensionista", font_texto_8));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    table_aux.AddCell(cell);

                    cell = new PdfPCell(new Phrase("", font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    table_aux.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Huella Digital", font_texto_8));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    table_aux.AddCell(cell);

                    cell = new PdfPCell(new Phrase("", font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    table_aux.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Lugar y Fecha", font_texto_8));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    table_aux.AddCell(cell);
                    
                    cell = new PdfPCell();
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, null, null, solid);                    
                    table_aux.AddCell(cell);

                    document.Add(table_aux);
                }
                else
                {
                    Image image = Image.GetInstance(credito.FOTO);
                    image.ScaleToFit(50, 200);

                    float[] column_widths = { 3, 1 };
                    PdfPTable table_imagen = new PdfPTable(column_widths);
                    table_imagen.WidthPercentage = 100f;
                    table_imagen.DefaultCell.UseAscender = true;
                    table_imagen.DefaultCell.UseDescender = true;

                    cell = new PdfPCell(new Phrase("FIRMA ELECTRÓNICA", font_texto_firma_negrita));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, null, solid, null);
                    table_imagen.AddCell(cell);

                    cell = new PdfPCell(image);
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;                        
                    cell.CellEvent = new CustomBorder(null, solid, solid, solid);
                    cell.Rowspan = 5;
                    cell.Padding = 2;
                    table_imagen.AddCell(cell);

                    cell = new PdfPCell(new Phrase(credito.ASOAPENOM, font_texto_firma));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, null, null, null);
                    table_imagen.AddCell(cell);

                    cell = new PdfPCell(new Phrase("DNI : " + credito.ASODNI, font_texto_firma));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, null, null, null);
                    table_imagen.AddCell(cell);

                    cell = new PdfPCell(new Phrase(credito.TOKEN, font_texto_firma));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, null, null, null);
                    table_imagen.AddCell(cell);

                    cell = new PdfPCell(new Phrase(credito.FECREG_FIRMA_BIO, font_texto_firma));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, null, null, solid);
                    table_imagen.AddCell(cell);

                    float[] columnWidths_firma = { 1, 1};
                    table = new PdfPTable(columnWidths_firma);
                    table.WidthPercentage = 100;
                    table.DefaultCell.UseAscender = true;
                    table.DefaultCell.UseDescender = true;
                    table.SpacingBefore = 20;

                    cell = new PdfPCell();
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    table.AddCell(cell);

                    cell = new PdfPCell(table_imagen);
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    table.AddCell(cell);

                    cell = new PdfPCell();
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    table.AddCell(cell);

                    cell = new PdfPCell(new Phrase("FIRMA DEL QUE AUTORIZA", font_texto_firma));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    table.AddCell(cell);

                    document.Add(table);
                }

                document.Close();

            }
            catch (Exception ex)
            {
                if (document != null)
                    document.Close();
            }
            return arrayOutputStream_o;
        }
    }
}