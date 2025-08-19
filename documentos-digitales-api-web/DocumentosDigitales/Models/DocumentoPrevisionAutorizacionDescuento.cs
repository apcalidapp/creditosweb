using iTextSharp.text;
using iTextSharp.text.pdf;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class DocumentoPrevisionAutorizacionDescuento
    {
        public MemoryStream crearAutorizacionDescuentoPdf(PrevisionEntity entity, string firma_digital)
        {
            MemoryStream arrayOutputStream_o = new MemoryStream();
            Document document = new Document(PageSize.A4);
            try
            {

                string nombrado = "X";
                string contratado = "";
                string pensionista = "";
                string aporteMensual = "0.5% UIT Vigente";

                //si es una regularizacion la fecha de autorizacion debe ser la misma que tiene en el MMA
                if (entity.CODPRODUCTO!=null && entity.CODPRODUCTO.Equals("AFILIACIONES-REGULARIZAR"))
                {
                    if(entity.FECAUTDESAPO != null)
                    {
                        entity.AUTDESCUENTO_ANIO = entity.FECAUTDESAPO.Substring(6, 4);
                        entity.AUTDESCUENTO_MES = getMesNombre(entity.FECAUTDESAPO.Substring(3, 2));
                    }
                }
                else
                {
                    if (entity.AUTDESCUENTO_MES == null)
                        entity.AUTDESCUENTO_MES = getMesSiguienteNombre(DateTime.Now);
                    if (entity.AUTDESCUENTO_ANIO == null)
                        entity.AUTDESCUENTO_ANIO = DateTime.Now.AddMonths(1).Year.ToString();
                }

                if (entity.CRONOGRAMA_MES_INICIO == null)
                    entity.CRONOGRAMA_MES_INICIO = "_____________";
                if (entity.CRONOGRAMA_MES_FIN == null)
                    entity.CRONOGRAMA_MES_FIN = "_____________";
                if (entity.CRONOGRAMA_ANIO_INICIO == null)
                    entity.CRONOGRAMA_ANIO_INICIO = "_______";
                if (entity.CRONOGRAMA_ANIO_FIN == null)
                    entity.CRONOGRAMA_ANIO_FIN = "_______";

                string descuentoMensual = "";//string.Format("{0:#,##0.00}", credito.CRECUOTA);
                string totalDescontar = "";
              
                LineDash solid = new SolidLine();
                solid.setLineaWidth(0.5f);

                document.SetMargins(40, 40, 20, 20);
                PdfWriter writer = PdfWriter.GetInstance(document, arrayOutputStream_o);
                HeaderPAPageEventMinedu pageEvent = new HeaderPAPageEventMinedu();
                writer.PageEvent = pageEvent;
                document.Open();

                Font font_titulo = FontFactory.GetFont("Helvetica", 12F, Font.BOLD);
                Font font_texto = FontFactory.GetFont("Helvetica", 11F, Font.NORMAL);
                Font font_texto_bold = FontFactory.GetFont("Helvetica", 11F, Font.BOLD);
                Font font_texto_9 = FontFactory.GetFont("Helvetica", 9F, Font.NORMAL);

                string texto = "";

                Paragraph parrafo = new Paragraph("FORMATO N° 01:", font_titulo);
                parrafo.Alignment = Element.ALIGN_CENTER;
                parrafo.SpacingAfter = 3;
                document.Add(parrafo);

                parrafo = new Paragraph("AUTORIZACIÓN DE DESCUENTO MEDIANTE LA PLANILLA ÚNICA DE PAGO", font_titulo);
                parrafo.Alignment=Element.ALIGN_CENTER;
                parrafo.SpacingAfter=10;
                document.Add(parrafo);

                float[] columnWidths = { 1 };
                PdfPTable table = new PdfPTable(columnWidths);
                table.WidthPercentage = 100f;
                table.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;

                parrafo = new Paragraph("Yo, ", font_texto);
                parrafo.Add(new Chunk(ObjectUtil.GetStringOrEmpty(entity.ASOAPEPAT+" "+entity.ASOAPEMAT+" "+entity.ASOAPENOM), font_texto_bold));
                parrafo.Add(new Chunk("   identificado con DNI Nº ", font_texto));
                parrafo.Add(new Chunk(ObjectUtil.GetStringOrEmpty(entity.ASODNI), font_texto_bold));

                PdfPCell cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.PaddingBottom=5;
                table.AddCell(cell);

                texto = "";
                texto += "Autorizo de manera expresa para que a través de la planilla única de pago (Sistema Único de Planillas - ";
                texto += "SUP) se descuente de mis remuneraciones y/o pensiones mensuales, el compromiso adquirido con la ";
                texto += "entidad regulada por el D.S. Nº 010-2014-EF y Oficio Múltiple Nº 061-2016-MINEDU /";
                texto += "VMGP-DIGEDD-DITEN, según el siguiente detalle:";
                cell = new PdfPCell(new Phrase(texto, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.PaddingBottom=5;
                table.AddCell(cell);

                document.Add(table);

                float[] columnWidths_x = { 1, 0.1f, 0.1f, 0.1f, 0.1f, 3,0.02f};
                PdfPTable tablex = new PdfPTable(columnWidths_x);
                tablex.WidthPercentage = 100f;
                tablex.DefaultCell.UseAscender = true;
                tablex.DefaultCell.UseDescender = true;

                cell = new PdfPCell(new Phrase("Condición laboral (marcar)", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Rowspan=3;
                tablex.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.Rowspan=3;
                tablex.AddCell(cell);

                cell = new PdfPCell(new Phrase("(", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tablex.AddCell(cell);
                
                cell = new PdfPCell(new Phrase(nombrado, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tablex.AddCell(cell);
               

                cell = new PdfPCell(new Phrase(")", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tablex.AddCell(cell);

                cell = new PdfPCell(new Phrase("Nombrado", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tablex.AddCell(cell);

                cell = new PdfPCell(new Phrase(" "));
                cell.Border = PdfPCell.NO_BORDER;
                tablex.AddCell(cell);

                cell = new PdfPCell(new Phrase("(", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tablex.AddCell(cell);

                cell = new PdfPCell(new Phrase(contratado, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tablex.AddCell(cell);

                cell = new PdfPCell(new Phrase(")", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tablex.AddCell(cell);

                cell = new PdfPCell(new Phrase("Contratado", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tablex.AddCell(cell);

                cell = new PdfPCell(new Phrase(" "));
                cell.Border = PdfPCell.NO_BORDER;
                tablex.AddCell(cell);

                cell = new PdfPCell(new Phrase("(", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tablex.AddCell(cell);

                cell = new PdfPCell(new Phrase(pensionista, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tablex.AddCell(cell);

                cell = new PdfPCell(new Phrase(")", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tablex.AddCell(cell);

                cell = new PdfPCell(new Phrase("Pensionista", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tablex.AddCell(cell);

                cell = new PdfPCell(new Phrase(" "));
                cell.Border = PdfPCell.NO_BORDER;
                tablex.AddCell(cell);

                cell = new PdfPCell(new Phrase("IGED (DRE/UGEL):", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tablex.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                tablex.AddCell(cell);

               
                cell = new PdfPCell(new Phrase(entity.UGEL, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                cell.Colspan=4;
                tablex.AddCell(cell);
               
                cell = new PdfPCell(new Phrase(" "));
                cell.Border = PdfPCell.NO_BORDER;
                tablex.AddCell(cell);
                             

                float[] columnWidths_d = { 2, 0.5f, 2, 0.5f, 2, 0.5f, 2, 0.5f };
                PdfPTable tabled = new PdfPTable(columnWidths_d);
                tabled.WidthPercentage = 100f;
                tabled.DefaultCell.UseAscender = true;
                tabled.DefaultCell.UseDescender = true;

                cell = new PdfPCell(new Phrase("Sindicales", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tabled.AddCell(cell);

                cell = new PdfPCell(new Phrase("(  )", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tabled.AddCell(cell);

                cell = new PdfPCell(new Phrase("Fondo de Bienestar", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tabled.AddCell(cell);

                cell = new PdfPCell(new Phrase("(X)", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tabled.AddCell(cell);

                cell = new PdfPCell(new Phrase("Cooperativa", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tabled.AddCell(cell);

                cell = new PdfPCell(new Phrase("(  )", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tabled.AddCell(cell);

                cell = new PdfPCell(new Phrase("Suberv. SBS", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tabled.AddCell(cell);

                cell = new PdfPCell(new Phrase("(  )", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tabled.AddCell(cell);

                PdfPTable tablee = new PdfPTable(columnWidths_d);
                tablee.WidthPercentage = 100f;
                tablee.DefaultCell.UseAscender = true;
                tablee.DefaultCell.UseDescender = true;

                cell = new PdfPCell(new Phrase("Alimentación", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                cell.FixedHeight=20;
                tablee.AddCell(cell);

                cell = new PdfPCell(new Phrase("(  )", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tablee.AddCell(cell);

                cell = new PdfPCell(new Phrase("Salud", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tablee.AddCell(cell);

                cell = new PdfPCell(new Phrase("(  )", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tablee.AddCell(cell);

                cell = new PdfPCell(new Phrase("Educación", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tablee.AddCell(cell);

                cell = new PdfPCell(new Phrase("(X)", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tablee.AddCell(cell);

                cell = new PdfPCell(new Phrase("Vivienda", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tablee.AddCell(cell);

                cell = new PdfPCell(new Phrase("(X)", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tablee.AddCell(cell);

                cell = new PdfPCell(new Phrase("Esparcimiento", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                cell.FixedHeight=20;
                tablee.AddCell(cell);

                cell = new PdfPCell(new Phrase("(X)", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tablee.AddCell(cell);

                cell = new PdfPCell(new Phrase("Sepelio", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tablee.AddCell(cell);

                cell = new PdfPCell(new Phrase("(  )", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tablee.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tablee.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tablee.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tablee.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tablee.AddCell(cell);

                float[] columnWidths_y = { 1, 0.1f, 4 };
                PdfPTable tabley = new PdfPTable(columnWidths_y);
                tabley.WidthPercentage = 100f;
                tabley.DefaultCell.UseAscender = true;
                tabley.DefaultCell.UseDescender = true;

                cell = new PdfPCell(new Phrase("Razón Social", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tabley.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                tabley.AddCell(cell);

                cell = new PdfPCell(new Phrase("DERRAMA MAGISTERIAL", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tabley.AddCell(cell);

                cell = new PdfPCell(new Phrase("RUC", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tabley.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                tabley.AddCell(cell);

                cell = new PdfPCell(new Phrase("20136424867", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tabley.AddCell(cell);

                cell = new PdfPCell(new Phrase("Marcar grupo de descuento", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tabley.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                tabley.AddCell(cell);

                cell = new PdfPCell(tabled);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.PaddingRight=2;
                tabley.AddCell(cell);

                cell = new PdfPCell(new Phrase("En caso de ser Fondo de Bienestar, marcar el concepto de atención:", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Colspan=3;
                tabley.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                tabley.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                tabley.AddCell(cell);

                cell = new PdfPCell(tablee);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.PaddingRight=2;
                tabley.AddCell(cell);


                float[] columnWidths_a = { 1.3f, 1 };
                PdfPTable tablea = new PdfPTable(columnWidths_a);
                tablea.WidthPercentage = 100f;;
                tablea.DefaultCell.UseAscender = true;
                tablea.DefaultCell.UseDescender = true;

                cell = new PdfPCell(new Phrase("Aporte mensual S/", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tablea.AddCell(cell);

                cell = new PdfPCell(new Phrase(aporteMensual, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tablea.AddCell(cell);

                PdfPTable tableb = new PdfPTable(columnWidths_a);
                tableb.WidthPercentage = 100f;;
                tableb.DefaultCell.UseAscender = true;
                tableb.DefaultCell.UseDescender = true;

                cell = new PdfPCell(new Phrase("Dscto. mensual S/", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tableb.AddCell(cell);

                cell = new PdfPCell(new Phrase(descuentoMensual, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tableb.AddCell(cell);

                PdfPTable tablef = new PdfPTable(columnWidths_a);
                tablef.WidthPercentage = 100f;;
                tablef.DefaultCell.UseAscender = true;
                tablef.DefaultCell.UseDescender = true;

                cell = new PdfPCell(new Phrase("Total a descontar S/", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tablef.AddCell(cell);

                cell = new PdfPCell(new Phrase(totalDescontar, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tablef.AddCell(cell);


                float[] columnWidths_z = { 0.6f, 4, 2, 4 };
                PdfPTable tablez = new PdfPTable(columnWidths_z);
                tablez.WidthPercentage = 100f;
                tablez.DefaultCell.UseAscender = true;
                tablez.DefaultCell.UseDescender = true;

                
                cell = new PdfPCell(new Phrase("( X )", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tablez.AddCell(cell);
               

                cell = new PdfPCell(new Phrase("Aportes obligatorios mensuales (sindicales, socios cooperativos, asociaciones, etc.)", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Colspan=3;
                tablez.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                tablez.AddCell(cell);

                
                parrafo = new Paragraph("Inicio: Mes ");
                parrafo.Add(new Chunk(entity.AUTDESCUENTO_MES, font_texto_bold));
                parrafo.Add(new Chunk(" Año ", font_texto));
                parrafo.Add(new Chunk(entity.AUTDESCUENTO_ANIO, font_texto_bold));
                

                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Colspan=2;
                tablez.AddCell(cell);

                cell = new PdfPCell(tablea);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.PaddingRight=2;
                tablez.AddCell(cell);

                cell = new PdfPCell(new Phrase("(  )", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tablez.AddCell(cell);

                cell = new PdfPCell(new Phrase("Compromiso por créditos, alimentos, servicios y otros", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Colspan=3;
                tablez.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                tablez.AddCell(cell);

                parrafo = new Paragraph("Inicio: Mes ");
                parrafo.Add(new Chunk(entity.CRONOGRAMA_MES_INICIO, font_texto_bold));
                parrafo.Add(new Chunk(" Año ", font_texto));
                parrafo.Add(new Chunk(entity.CRONOGRAMA_ANIO_INICIO, font_texto_bold));
                parrafo.Add(new Chunk(" Termino: Mes ", font_texto));
                parrafo.Add(new Chunk(entity.CRONOGRAMA_MES_FIN, font_texto_bold));
                parrafo.Add(new Chunk(" Año ", font_texto));
                parrafo.Add(new Chunk(entity.CRONOGRAMA_ANIO_FIN, font_texto_bold));

                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Colspan=3;
                tablez.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                tablez.AddCell(cell);

                cell = new PdfPCell(tableb);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.PaddingTop=5;
                cell.PaddingBottom=10;
                tablez.AddCell(cell);

                cell = new PdfPCell(new Phrase("Nro. Cuotas:" + entity.CRENUMCUO, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.PaddingTop=5;
                cell.PaddingBottom=10;
                tablez.AddCell(cell);

                cell = new PdfPCell(tablef);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.PaddingTop=5;
                cell.PaddingBottom=10;
                cell.PaddingRight=2;
                tablez.AddCell(cell);

                float[] columnWidths_mensaje = { 0.2f, 5 };
                table = new PdfPTable(columnWidths_mensaje);
                table.WidthPercentage = 100f;;
                table.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;

                cell = new PdfPCell(new Phrase("1.", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell.CellEvent=new CustomBorder(solid, null, solid, null);
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("DATOS LABORALES DEL QUE AUTORIZA:", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent=new CustomBorder(null, solid, solid, null);
                cell.PaddingTop=5;
                table.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent=new CustomBorder(solid, null, null, null);
                table.AddCell(cell);

                cell = new PdfPCell(tablex);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent=new CustomBorder(null, solid, null, null);
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("2.", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell.CellEvent=new CustomBorder(solid, null, null, null);
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("DATOS DE LA ENTIDAD CON QUIEN SE ASUME EL COMPROMISO", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent=new CustomBorder(null, solid, null, null);
                cell.PaddingTop=5;
                table.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent=new CustomBorder(solid, null, null, null);
                table.AddCell(cell);

                cell = new PdfPCell(tabley);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent=new CustomBorder(null, solid, null, null);
                table.AddCell(cell);


                cell = new PdfPCell(new Phrase("3.", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent=new CustomBorder(solid, null, null, null);
                cell.PaddingTop=5;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("DETALLE DEL COMPROMISO Y DESCUENTO:", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent=new CustomBorder(null, solid, null, null);
                cell.PaddingTop=5;
                table.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent=new CustomBorder(solid, null, null, solid);
                table.AddCell(cell);

                cell = new PdfPCell(tablez);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent=new CustomBorder(null, solid, null, solid);
                table.AddCell(cell);

                document.Add(table);

                parrafo = new Paragraph(" ");
                document.Add(parrafo);

                float[] columnWidthsR = { 0.05F,1 };
                table = new PdfPTable(columnWidthsR);
                table.WidthPercentage = 100f;;
                table.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;

                cell = new PdfPCell(new Phrase("(  )", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("Se ha verificado del promedio de las 3 últimas remuneraciones mensuales y el presente compromiso está dentro de los alcances del 50% del monto neto.", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                document.Add(table);


                if (firma_digital.Equals("SI"))
                {
                    //Tabla para la Firma electronica 
                    Image image = Image.GetInstance(entity.FOTO);
                    image.ScaleToFit(60, 220);

                    float[] column_widths = { 3.7f, 1.7f };
                    PdfPTable table_imagen = new PdfPTable(column_widths);
                    table_imagen.WidthPercentage = 100f;
                    table_imagen.DefaultCell.UseAscender = true;
                    table_imagen.DefaultCell.UseDescender = true;
                    table_imagen.SpacingBefore =25;

                    cell = new PdfPCell(new Phrase("FIRMA ELECTRÓNICA", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, null, solid, null);
                    table_imagen.AddCell(cell);

                    cell = new PdfPCell(image);
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, solid, solid, solid);
                    cell.Rowspan = 5;
                    cell.Padding = 2;
                    table_imagen.AddCell(cell);

                    cell = new PdfPCell(new Phrase(ObjectUtil.GetStringOrEmpty(entity.ASOAPEPAT + " " + entity.ASOAPEMAT + " " + entity.ASOAPENOM), font_texto_9));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, null, null, null);
                    table_imagen.AddCell(cell);

                    cell = new PdfPCell(new Phrase("DNI : " + entity.ASODNI, font_texto_9));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, null, null, null);
                    table_imagen.AddCell(cell);

                    cell = new PdfPCell(new Phrase(entity.TOKEN, font_texto_9));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, null, null, null);
                    table_imagen.AddCell(cell);

                   
                    cell = new PdfPCell(new Phrase(entity.FECREG_FIRMA_BIO, font_texto_9));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, null, null, solid);
                    table_imagen.AddCell(cell);
                                            

                    float[] columnWidths_firma = { 1, 1.3f, 1 };
                    table = new PdfPTable(columnWidths_firma);
                    table.WidthPercentage = 100;
                    table.DefaultCell.UseAscender = true;
                    table.DefaultCell.UseDescender = true;
                    table.SpacingAfter = 5;

                    cell = new PdfPCell();
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_CENTER;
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

                    cell = new PdfPCell();
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    table.AddCell(cell);

                    cell = new PdfPCell(new Phrase("FIRMA DEL QUE AUTORIZA", font_texto_9));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    table.AddCell(cell);

                    cell = new PdfPCell();
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    table.AddCell(cell);

                    document.Add(table);
                }
                else
                {
                    if (entity.TIPOFIRMA != null && entity.TIPOFIRMA.Equals("AUDIO") )
                    {
                        //Tabla para la Firma de audio
                        //string thisApp = HttpContext.Current.Request.PhysicalApplicationPath.ToString();                        
                        //Image image = Image.GetInstance(thisApp + "/img/audio.png");
                        //image.ScaleToFit(60, 220);

                        float[] column_widths = { 5.2f };
                        PdfPTable table_imagen = new PdfPTable(column_widths);
                        table_imagen.WidthPercentage = 100f;
                        table_imagen.DefaultCell.UseAscender = true;
                        table_imagen.DefaultCell.UseDescender = true;
                        table_imagen.SpacingBefore = 25;

                        cell = new PdfPCell(new Phrase("FIRMA ELECTRÓNICA", font_texto_bold));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(solid, solid, solid, null);
                        table_imagen.AddCell(cell);

                        cell = new PdfPCell(new Phrase("GRABACIÓN DE VOZ", font_texto_bold));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(solid, solid, null, null);
                        table_imagen.AddCell(cell);

                        cell = new PdfPCell(new Phrase(ObjectUtil.GetStringOrEmpty(entity.ASOAPEPAT + " " + entity.ASOAPEMAT + " " + entity.ASOAPENOM), font_texto_9));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(solid, solid, null, null);
                        table_imagen.AddCell(cell);

                        cell = new PdfPCell(new Phrase("DNI: " + entity.ASODNI, font_texto_9));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(solid, solid, null, null);
                        table_imagen.AddCell(cell);

                        cell = new PdfPCell(new Phrase("CÓDIGO: " + entity.TOKEN.ToString(), font_texto_9));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(solid, solid, null, null);
                        table_imagen.AddCell(cell);

                        
                        cell = new PdfPCell(new Phrase("FECHA: " + entity.FECREG_AUDIO, font_texto_9));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(solid, solid, null, null);
                        table_imagen.AddCell(cell);
                       

                        cell = new PdfPCell(new Phrase("DPTO: " + entity.DPTO, font_texto_9));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(solid, solid, null, solid);
                        table_imagen.AddCell(cell);

                        float[] columnWidths_firma = { 1, 1.3f, 1 };
                        table = new PdfPTable(columnWidths_firma);
                        table.WidthPercentage = 100;
                        table.DefaultCell.UseAscender = true;
                        table.DefaultCell.UseDescender = true;
                        table.SpacingAfter = 5;

                        cell = new PdfPCell();
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_CENTER;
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

                        cell = new PdfPCell();
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.HorizontalAlignment = Element.ALIGN_LEFT;
                        cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                        table.AddCell(cell);

                        cell = new PdfPCell(new Phrase("FIRMA DEL QUE AUTORIZA", font_texto_9));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                        table.AddCell(cell);

                        cell = new PdfPCell();
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.HorizontalAlignment = Element.ALIGN_LEFT;
                        cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                        table.AddCell(cell);

                        document.Add(table);
                    }
                    else
                    {
                        //Tabla para la Firma manuscrita
                        float[] columnWidthsAux = { 1 };
                        PdfPTable table_aux = new PdfPTable(columnWidthsAux);
                        table_aux.WidthPercentage = 100f;
                        table_aux.DefaultCell.UseAscender = true;
                        table_aux.DefaultCell.UseDescender = true;

                        cell = new PdfPCell(new Phrase("Lugar y fecha _____________________________________________", font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.HorizontalAlignment = Element.ALIGN_LEFT;
                        cell.VerticalAlignment = Element.ALIGN_TOP;
                        cell.Colspan = 3;
                        cell.FixedHeight = 90;
                        table_aux.AddCell(cell);

                        cell = new PdfPCell(new Phrase("Firma del que autoriza\n", font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                        cell.CellEvent = new CustomBorder(null, null, solid, null);
                        table_aux.AddCell(cell);

                        cell = new PdfPCell();
                        cell.Border = PdfPCell.NO_BORDER;
                        table_aux.AddCell(cell);

                        float[] columnWidthsH = { 1.5f, 0.5f, 6 };
                        table = new PdfPTable(columnWidthsH);
                        table.WidthPercentage = 100f; ;
                        table.DefaultCell.UseAscender = true;
                        table.DefaultCell.UseDescender = true;
                        table.SpacingBefore = 10;

                        cell = new PdfPCell();
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_TOP;
                        cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                        cell.FixedHeight = 100;
                        table.AddCell(cell);

                        cell = new PdfPCell();
                        cell.Border = PdfPCell.NO_BORDER;
                        table.AddCell(cell);

                        cell = new PdfPCell(table_aux);
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_TOP;
                        cell.Rowspan = 2;
                        table.AddCell(cell);

                        cell = new PdfPCell(new Phrase("Huella", font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_TOP;
                        table.AddCell(cell);

                        cell = new PdfPCell();
                        cell.Border = PdfPCell.NO_BORDER;
                        table.AddCell(cell);

                        document.Add(table);
                    }                    
                }
                
                float[] columnWidthsF = { 5, 0.3f, 5 };
                table = new PdfPTable(columnWidthsF);
                table.WidthPercentage = 100f;;
                table.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;
                table.SpacingBefore=70;

                cell = new PdfPCell(new Phrase("V°B° del Rep. de la Entidad", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent=new CustomBorder(null, null, solid, null);
                table.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("V°B° del Administrador de la IGED", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent=new CustomBorder(null, null, solid, null);
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("Para contar con el VºBº del Administrador de la IGED, el formato debe estar debidamente llenado y con la firma del servidor que autoriza y la entidad con quien asume el compromiso.", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.PaddingTop=15;
                cell.Colspan=3;
                table.AddCell(cell);
                /*
                cell = new PdfPCell(new Phrase("F.Impresión : " + StringUtil.getString(credito.FECHA_HORA) + " / " + StringUtil.getString(credito.USUARIO) + " / " + StringUtil.getString(credito.OFICINA) + " / N°Crédito : " + StringUtil.getString(credito.CREDID), font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.PaddingTop=15;
                cell.Colspan=3;
                table.AddCell(cell);
                */
                document.Add(table);


                document.Close();

            }
            catch (Exception ex)
            {
                if (document != null)
                    document.Close();
            }
            try
            {
                PdfReader.unethicalreading = true;
                //PdfReader reader = new PdfReader(arrayOutputStream_o.toByteArray());
                //PdfReader reader = new PdfReader(arrayOutputStream_o.toByteArray());
                //PdfStamper stamper = new PdfStamper(reader, arrayOutputStream_e);
                //stamper.setEncryption(solicitud.getDni().getBytes(), null, PdfWriter.ALLOW_PRINTING, PdfWriter.ENCRYPTION_AES_128 | PdfWriter.DO_NOT_ENCRYPT_METADATA);
                //stamper.close();
                //reader.close();
            }
            catch (Exception ex)
            {

            }
            return arrayOutputStream_o;
        }

        private string getMesSiguienteNombre(DateTime fecha)
        {

           fecha =DateTime.Now.AddMonths(1);
           string mes = "";


            switch (fecha.Month)
            {
                case 1:
                    mes =   "Enero";
                    break;
                case 2:
                    mes = "Febrero";
                    break;
                case 3:
                    mes ="Marzo";
                    break;
                case 4:    
                    mes = "Abril";
                    break;
                case 5:
                    mes = "Mayo";
                    break;
                case 6:
                    mes = "Junio";
                    break;
                case 7:
                    mes = "Julio";
                    break;
                case 8:
                    mes = "Agosto";
                    break;
                case 9:
                    mes ="Septiembre";
                    break;
                case 10:
                    mes =  "Octubre";
                    break;
                case 11:
                    mes = "Noviembre";
                    break;
                case 12:
                    mes = "Diciembre";
                    break;
            };

            return mes;
        }

        private string getMesNombre(string mes)
        {                      

            switch (mes)
            {
                case "01":
                    mes = "Enero";
                    break;
                case "02":
                    mes = "Febrero";
                    break;
                case "03":
                    mes = "Marzo";
                    break;
                case "04":
                    mes = "Abril";
                    break;
                case "05":
                    mes = "Mayo";
                    break;
                case "06":
                    mes = "Junio";
                    break;
                case "07":
                    mes = "Julio";
                    break;
                case "08":
                    mes = "Agosto";
                    break;
                case "09":
                    mes = "Septiembre";
                    break;
                case "10":
                    mes = "Octubre";
                    break;
                case "11":
                    mes = "Noviembre";
                    break;
                case "12":
                    mes = "Diciembre";
                    break;
            };

            return mes;
        }
    }
}