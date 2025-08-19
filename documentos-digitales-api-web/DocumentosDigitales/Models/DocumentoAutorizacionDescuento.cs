using DocumentosDigitales.Models;
using iTextSharp.text;
using iTextSharp.text.pdf;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web;
using static iTextSharp.text.pdf.events.IndexEvents;

namespace DocumentosDigitales.Models
{
    public class DocumentoAutorizacionDescuento
    {

        public MemoryStream crearAutorizacionDescuentoPdf(CreditoEntity credito,List<CreditoEntity> listaCreditos, bool facial = false) {
            MemoryStream arrayOutputStream_o = new MemoryStream();
            Document document = new Document(PageSize.A4);
            try {
                document.SetMargins(40, 40, 15, 15);
                PdfWriter writer = PdfWriter.GetInstance(document, arrayOutputStream_o);
                HeaderPAPageEvent pageEvent = new HeaderPAPageEvent();
                writer.PageEvent = pageEvent;
                document.Open();

                for (int i=0; i<listaCreditos.Count; i++)
                {
                    agregarPaginaAutDscto(document, arrayOutputStream_o, credito, listaCreditos[i], facial);
                    if (listaCreditos.Count > 0)
                    {
                        if(i >=0 && i <listaCreditos.Count-1)
                        document.NewPage();                        
                    }
                      
                }                
                
                document.Close();
            }
            catch(Exception ex) {
                if (document != null)
                    document.Close();
            }
            return arrayOutputStream_o;
        }


        public void agregarPaginaAutDscto(Document document, MemoryStream arrayOutputStream_o, CreditoEntity credito, CreditoEntity detalle, bool facial = false)
        {
            try
            {
                string nombrado = "";
                string contratado = "";
                string pensionista = "";
                string aporteObligatorio = "";
                string aporteMensual = "";
                if (credito.ASOTIPID.Equals("DO"))
                {
                    nombrado = "x";
                    aporteObligatorio = "x";
                    aporteMensual = "0.5% de la UIT vigente";
                }
                if (credito.ASOTIPID.Equals("CO"))
                {
                    contratado = "x";
                }
                if (credito.ASOTIPID.Equals("CE"))
                {
                    pensionista = "x";
                }
                if (credito.AUTDESCUENTO_MES == null)
                    credito.AUTDESCUENTO_MES = "_____________";
                if (credito.AUTDESCUENTO_ANIO == null)
                    credito.AUTDESCUENTO_ANIO = "_______";
                if (credito.CRONOGRAMA_MES_INICIO == null)
                    credito.CRONOGRAMA_MES_INICIO = "_____________";
                if (credito.CRONOGRAMA_MES_FIN == null)
                    credito.CRONOGRAMA_MES_FIN = "_____________";
                if (credito.CRONOGRAMA_ANIO_INICIO == null)
                    credito.CRONOGRAMA_ANIO_INICIO = "_______";
                if (credito.CRONOGRAMA_ANIO_FIN == null)
                    credito.CRONOGRAMA_ANIO_FIN = "_______";

                //string descuentoMensual = string.Format("{0:#,##0.00}", credito.CRECUOTA);
                //string totalDescontar = string.Format("{0:#,##0.00}", credito.CRESDOACT);

                LineDash solid = new SolidLine();
                solid.setLineaWidth(0.5f);

               
                Font font_titulo = FontFactory.GetFont("Helvetica", 12F, Font.BOLD);
                Font font_texto = FontFactory.GetFont("Helvetica", 11F, Font.NORMAL);
                Font font_texto_bold = FontFactory.GetFont("Helvetica", 11F, Font.BOLD);
                Font font_texto_9 = FontFactory.GetFont("Helvetica", 9F, Font.NORMAL);
                Font font_texto_firma = FontFactory.GetFont("Helvetica", 7F, Font.NORMAL);
                Font font_texto_firma_negrita = FontFactory.GetFont("Helvetica", 7F, Font.BOLD);

                string texto = "";
                texto = "AUTORIZACIÓN DE DESCUENTO MEDIANTE LA PLANILLA ÚNICA DE PAGO" + (detalle.TITULO_CONVENIO);

                Paragraph parrafo = new Paragraph(texto, font_titulo);
                parrafo.Alignment = Element.ALIGN_CENTER;
                parrafo.SpacingAfter = 10;
                document.Add(parrafo);

                float[] columnWidths = { 1 };
                PdfPTable table = new PdfPTable(columnWidths);
                table.WidthPercentage = 100f;
                table.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;

                parrafo = new Paragraph("Yo, ", font_texto);
                parrafo.Add(new Chunk(ObjectUtil.GetStringOrEmpty(credito.ASOAPENOM), font_texto_bold));
                parrafo.Add(new Chunk(" identificado con DNI Nº ", font_texto));
                parrafo.Add(new Chunk(ObjectUtil.GetStringOrEmpty(credito.ASODNI), font_texto_bold));

                PdfPCell cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.PaddingBottom = 5;
                table.AddCell(cell);

                texto = "";
                texto += "Autorizo de manera expresa para que a través de la planilla única de pago (Sistema Único de Planillas - ";
                texto += "SUP) se descuente de mis remuneraciones y/o pensiones mensuales, el compromiso adquirido con la ";
                texto += "entidad regulada por el D.S. Nº 010-2014-EF y Oficio Múltiple Nº 061-2016-MINEDU /";
                texto += "VMGP-DIGEDD-DITEM, según el siguiente detalle:";
                cell = new PdfPCell(new Phrase(texto, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.PaddingBottom = 5;
                table.AddCell(cell);

                document.Add(table);

                float[] columnWidths_x = { 1, 0.1f, 0.1f, 0.1f, 0.1f, 3 };
                PdfPTable tablex = new PdfPTable(columnWidths_x);
                tablex.WidthPercentage = 100f;
                tablex.DefaultCell.UseAscender = true;
                tablex.DefaultCell.UseDescender = true;

                cell = new PdfPCell(new Phrase("Condición laboral (marcar)", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Rowspan = 3;
                tablex.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.Rowspan = 3;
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

                cell = new PdfPCell(new Phrase("IGED (DRE/UGEL)", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tablex.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                tablex.AddCell(cell);

                cell = new PdfPCell(new Phrase(credito.UGEL, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Colspan = 4;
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

                cell = new PdfPCell(new Phrase("( )", font_texto));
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

                cell = new PdfPCell(new Phrase("(x)", font_texto));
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

                cell = new PdfPCell(new Phrase("()", font_texto));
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

                cell = new PdfPCell(new Phrase("( )", font_texto));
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
                cell.FixedHeight = 20;
                tablee.AddCell(cell);

                cell = new PdfPCell(new Phrase("( )", font_texto));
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

                cell = new PdfPCell(new Phrase("( )", font_texto));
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

                cell = new PdfPCell(new Phrase("( )", font_texto));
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

                cell = new PdfPCell(new Phrase("( )", font_texto));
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
                cell.FixedHeight = 20;
                tablee.AddCell(cell);

                cell = new PdfPCell(new Phrase("( )", font_texto));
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

                cell = new PdfPCell(new Phrase("( )", font_texto));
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
                cell.PaddingRight = 2;
                tabley.AddCell(cell);

                cell = new PdfPCell(new Phrase("En caso de ser Fondo de Bienestar, marcar el concepto de atención:", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Colspan = 3;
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
                cell.PaddingRight = 2;
                tabley.AddCell(cell);


                float[] columnWidths_a = { 1.3f, 1 };
                PdfPTable tablea = new PdfPTable(columnWidths_a);
                tablea.WidthPercentage = 100f; ;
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
                tableb.WidthPercentage = 100f; ;
                tableb.DefaultCell.UseAscender = true;
                tableb.DefaultCell.UseDescender = true;

                cell = new PdfPCell(new Phrase("Dscto. mensual S/", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tableb.AddCell(cell);

                cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", detalle.CRECUOTA), font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tableb.AddCell(cell);

                PdfPTable tablef = new PdfPTable(columnWidths_a);
                tablef.WidthPercentage = 100f; ;
                tablef.DefaultCell.UseAscender = true;
                tablef.DefaultCell.UseDescender = true;

                cell = new PdfPCell(new Phrase("Total a descontar S/", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tablef.AddCell(cell);

                cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", detalle.CRESDOACT), font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tablef.AddCell(cell);


                float[] columnWidths_z = { 0.4f, 4, 2, 4 };
                PdfPTable tablez = new PdfPTable(columnWidths_z);
                tablez.WidthPercentage = 100f; ;
                tablez.DefaultCell.UseAscender = true;
                tablez.DefaultCell.UseDescender = true;

                cell = new PdfPCell(new Phrase("(" + aporteObligatorio + ")", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tablez.AddCell(cell);

                cell = new PdfPCell(new Phrase("Aportes obligatorios mensuales (sindicales, socios cooperativos, asociaciones, etc.)", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Colspan = 3;
                tablez.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                tablez.AddCell(cell);

                parrafo = new Paragraph("Inicio Mes ");
                parrafo.Add(new Chunk(credito.AUTDESCUENTO_MES, font_texto_bold));
                parrafo.Add(new Chunk(" Año ", font_texto));
                parrafo.Add(new Chunk(credito.AUTDESCUENTO_ANIO, font_texto_bold));

                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Colspan = 2;
                tablez.AddCell(cell);

                cell = new PdfPCell(tablea);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.PaddingRight = 2;
                tablez.AddCell(cell);

                cell = new PdfPCell(new Phrase("(x)", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tablez.AddCell(cell);

                cell = new PdfPCell(new Phrase("Compromiso por créditos, alimentos, servicios y otros", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Colspan = 3;
                tablez.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                tablez.AddCell(cell);

                parrafo = new Paragraph("Inicio Mes ");
                parrafo.Add(new Chunk(detalle.CRONOGRAMA_MES_INICIO, font_texto_bold));
                parrafo.Add(new Chunk(" Año ", font_texto));
                parrafo.Add(new Chunk(detalle.CRONOGRAMA_ANIO_INICIO, font_texto_bold));
                parrafo.Add(new Chunk(" Termino Mes ", font_texto));
                parrafo.Add(new Chunk(detalle.CRONOGRAMA_MES_FIN, font_texto_bold));
                parrafo.Add(new Chunk(" Año ", font_texto));
                parrafo.Add(new Chunk(detalle.CRONOGRAMA_ANIO_FIN, font_texto_bold));

                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Colspan = 3;
                tablez.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                tablez.AddCell(cell);

                cell = new PdfPCell(tableb);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.PaddingTop = 5;
                cell.PaddingBottom = 10;
                tablez.AddCell(cell);

                cell = new PdfPCell(new Phrase("Nro. Cuotas:" + ((int)detalle.CRENUMCUO), font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.PaddingTop = 5;
                cell.PaddingBottom = 10;
                tablez.AddCell(cell);

                cell = new PdfPCell(tablef);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.PaddingTop = 5;
                cell.PaddingBottom = 10;
                cell.PaddingRight = 2;
                tablez.AddCell(cell);

                float[] columnWidths_mensaje = { 0.2f, 5 };
                table = new PdfPTable(columnWidths_mensaje);
                table.WidthPercentage = 100f; ;
                table.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;

                cell = new PdfPCell(new Phrase("1.", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, null, solid, null);
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("DATOS LABORALES DEL QUE AUTORIZA:", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(null, solid, solid, null);
                cell.PaddingTop = 5;
                table.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(solid, null, null, null);
                table.AddCell(cell);

                cell = new PdfPCell(tablex);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(null, solid, null, null);
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("2.", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, null, null, null);
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("DATOS DE LA ENTIDAD CON QUIEN SE ASUME EL COMPROMISO", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(null, solid, null, null);
                cell.PaddingTop = 5;
                table.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, null, null, null);
                table.AddCell(cell);

                cell = new PdfPCell(tabley);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(null, solid, null, null);
                table.AddCell(cell);


                cell = new PdfPCell(new Phrase("3.", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, null, null, null);
                cell.PaddingTop = 5;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("DETALLE DEL COMPROMISO Y DESCUENTO:", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(null, solid, null, null);
                cell.PaddingTop = 5;
                table.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, null, null, solid);
                table.AddCell(cell);

                cell = new PdfPCell(tablez);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(null, solid, null, solid);
                table.AddCell(cell);

                document.Add(table);

                float[] columnWidthsR = { 1 };
                table = new PdfPTable(columnWidthsR);
                table.WidthPercentage = 100f; ;
                table.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;

                cell = new PdfPCell(new Phrase("( ) Se ha verificado del promedio de las 3 últimas remuneraciones mensuales y el presente compromiso está dentro de los alcances del 50% del monto neto.", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                document.Add(table);

                if (!facial)
                {
                    float[] columnWidthsAux = { 1, 3, 1 };
                    PdfPTable table_aux = new PdfPTable(columnWidthsAux);
                    table_aux.WidthPercentage = 100f; ;
                    table_aux.DefaultCell.UseAscender = true;
                    table_aux.DefaultCell.UseDescender = true;

                    cell = new PdfPCell(new Phrase(credito.LUGAR_FECHA, font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.Colspan = 3;
                    cell.FixedHeight = 90;
                    table_aux.AddCell(cell);

                    cell = new PdfPCell();
                    cell.Border = PdfPCell.NO_BORDER;
                    table_aux.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Firma del que autoriza\n" + ObjectUtil.GetStringOrEmpty(credito.ASOAPENOM) + "\nDNI: " + ObjectUtil.GetStringOrEmpty(credito.ASODNI), font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    cell.CellEvent = new CustomBorder(null, null, solid, null);
                    table_aux.AddCell(cell);

                    cell = new PdfPCell();
                    cell.Border = PdfPCell.NO_BORDER;
                    table_aux.AddCell(cell);

                    float[] columnWidthsH = { 1, 6 };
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

                    document.Add(table);
                }
                else
                {
                    parrafo = new Paragraph(credito.LUGAR_FECHA, font_texto);
                    parrafo.Alignment = Element.ALIGN_LEFT;
                    document.Add(parrafo);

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

                    float[] columnWidths_firma = { 1, 1 };
                    table = new PdfPTable(columnWidths_firma);
                    table.WidthPercentage = 100;
                    table.DefaultCell.UseAscender = true;
                    table.DefaultCell.UseDescender = true;
                    table.SpacingAfter = 10;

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

                    cell = new PdfPCell(new Phrase("FIRMA DEL QUE AUTORIZA", font_texto_firma));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    table.AddCell(cell);

                    document.Add(table);
                }

                float[] columnWidthsF = { 5, 0.3f, 5 };
                table = new PdfPTable(columnWidthsF);
                table.WidthPercentage = 100f; ;
                table.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;
                table.SpacingBefore = 5;

                if (credito.TIPOCANAL == 3 || credito.TIPOCANAL == 4)
                {
                    Image imageX = null;
                    if (credito.FIRMA_DIG_GG != null)
                    {
                        imageX = Image.GetInstance(credito.FIRMA_DIG_GG);
                        imageX.ScaleToFit(200, 65);
                        cell = new PdfPCell(imageX);
                    }
                    else
                    {
                        cell = new PdfPCell(new Phrase(" ", font_texto));
                    }
                }
                else
                {
                    Image imageX = null;
                    if (credito.FIRMADIGN1 != null)
                    {
                        imageX = Image.GetInstance(credito.FIRMADIGN1);
                        imageX.ScaleToFit(200, 65);
                        cell = new PdfPCell(imageX);
                    }
                    else
                    {
                        cell = new PdfPCell(new Phrase(" ", font_texto));
                    }
                }
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.FixedHeight = 75;
                table.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.Colspan = 2;
                table.AddCell(cell);


               
                if (credito.TIPOCANAL == 3 || credito.TIPOCANAL == 4)
                {
                    
                    cell = new PdfPCell(new Phrase("\nV°B° del Rep. de la Entidad", font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.CellEvent = new CustomBorder(null, null, solid, null);
                    table.AddCell(cell);
                }
                else
                {
                    cell = new PdfPCell(new Phrase(ObjectUtil.GetStringOrEmpty(credito.NOMBRE_USUARIO) + "\nV°B° del Rep. de la Entidad", font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.CellEvent = new CustomBorder(null, null, solid, null);
                    table.AddCell(cell);
                }

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("V°B° del Administrador de la IGED", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(null, null, solid, null);
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("Para contar con el VºBº del Administrador de la IGED, el formato debe estar debidamente llenado y con la firma del servidor que autoriza y la entidad con quien asume el compromiso.", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.PaddingTop = 15;
                cell.Colspan = 3;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("F.Impresión : " + ObjectUtil.GetStringOrEmpty(credito.FECHA_HORA) + " / " + ObjectUtil.GetStringOrEmpty(credito.USUARIO) + " / " + ObjectUtil.GetStringOrEmpty(credito.OFICINA) + " / N°Crédito : " + ObjectUtil.GetStringOrEmpty(credito.CREDID), font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                //cell.PaddingTop = 15;
                cell.Colspan = 3;
                table.AddCell(cell);

                document.Add(table);

            }
            catch (Exception ex)
            {
                
            }

         
        }
    }
}