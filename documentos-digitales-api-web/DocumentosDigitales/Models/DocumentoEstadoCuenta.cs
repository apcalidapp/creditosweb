using iTextSharp.text;
using iTextSharp.text.pdf;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class DocumentoEstadoCuenta
    {
        public MemoryStream crearEstadoCuentaPdf(EstadoCuentaCabEntity obj,List<EstadoCuentaDetEntity> cobranza)
        {
            MemoryStream arrayOutputStream_o = new MemoryStream();
            Document document = new Document(PageSize.A4);
            try
            {
                LineDash solid = new SolidLine();
                //solid.setLineaWidth(0.5f);

                DashedLine dashline = new DashedLine();
                dashline.setLineaWidth(0.5f);
                dashline.setColor(0, 96, 165);


                document.SetMargins(20, 20, 20, 20);
                PdfWriter writer = PdfWriter.GetInstance(document, arrayOutputStream_o);
                HeaderPageEvent pageEvent = new HeaderPageEvent();
                writer.PageEvent = pageEvent;
                document.Open();

                Font font_titulo = FontFactory.GetFont("Helvetica", 14F, Font.BOLD);
                Font font_texto = FontFactory.GetFont("Helvetica", 10F, Font.NORMAL);
                Font font_texto_9 = FontFactory.GetFont("Helvetica", 9F, Font.NORMAL);
                Font font_texto_9_bold = FontFactory.GetFont("Helvetica", 9F, Font.BOLD);
                Font font_texto_bold = FontFactory.GetFont("Helvetica", 10F, Font.BOLD);
                Font font_texto_bold_italic = FontFactory.GetFont("Helvetica-Bold", 10F, Font.ITALIC);
                Paragraph parrafo = new Paragraph("ESTADO DE CUENTA DE CRÉDITO", font_titulo);
                parrafo.Alignment = Element.ALIGN_CENTER;
                parrafo.SpacingAfter = 10;
                document.Add(parrafo);

                float[] columnWidthGeneral = { 1 };
                PdfPTable table_general = new PdfPTable(columnWidthGeneral);
                table_general.WidthPercentage = 100;
                table_general.DefaultCell.UseAscender = true;
                table_general.DefaultCell.UseDescender = true;
                table_general.SpacingAfter = 15;

                float[] columnWidths_mensaje = { 3f, 0.2f, 4, 3, 0.2f, 3 };
                PdfPTable table = new PdfPTable(columnWidths_mensaje);
                table.WidthPercentage = 100f;
                table.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;
                //table.SpacingAfter = 15;

                PdfPCell cell = new PdfPCell(new Phrase("DOCENTE", font_texto_9_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(obj.ASOAPENOM, font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("TIPO DOCENTE", font_texto_9_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(obj.ASOTIPDES, font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("COD.MODULAR", font_texto_9_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(obj.ASOCODMOD + " " + obj.REGPENDES, font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("NÚMERO DE CRÉDITO", font_texto_9_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(obj.CREDID, font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("TIPO DE CRÉDITO", font_texto_9_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(obj.TIPCREDES, font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("DIRECCIÓN", font_texto_9_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(obj.ASODIR, font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Colspan = 4;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("DEPARTAMENTO", font_texto_9_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(obj.DPTODES, font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("PROVINCIA", font_texto_9_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(obj.CIUDDES, font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("DISTRITO", font_texto_9_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(obj.ZIPDES, font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Colspan = 4;
                table.AddCell(cell);


                cell = new PdfPCell(table);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                cell.Padding = 10;
                table_general.AddCell(cell);

                document.Add(table_general);

                float[] columnWidths = { 1,1,1 };
                table = new PdfPTable(columnWidths);
                table.WidthPercentage = 100f;
                table.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;

                cell = new PdfPCell(new Phrase("Saldo capital pendiente por pagar", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.PaddingLeft=10;
                cell.PaddingRight = 10;
                cell.PaddingTop = 10;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("Monto otorgado", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.PaddingLeft = 10;
                cell.PaddingRight = 10;
                cell.PaddingTop = 10;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("Cuotas", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.PaddingLeft = 10;
                cell.PaddingRight = 10;
                cell.PaddingTop = 10;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("S/ " + string.Format("{0:#,##0.00}", obj.SALCAP), font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.PaddingLeft = 10;
                cell.PaddingRight = 10;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("S/ " + string.Format("{0:#,##0.00}", obj.CREMTOOTOR), font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.PaddingLeft = 10;
                cell.PaddingRight = 10;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("" + Convert.ToInt16(obj.CRENUMCUO), font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.PaddingLeft = 10;
                cell.PaddingRight = 10;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("Fecha de otorgamiento", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.PaddingLeft = 10;
                cell.PaddingRight = 10;
                cell.PaddingTop = 10;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("Cuota", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.PaddingLeft = 10;
                cell.PaddingRight = 10;
                cell.PaddingTop = 10;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("Fecha de pago", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.PaddingLeft = 10;
                cell.PaddingRight = 10;
                cell.PaddingTop = 10;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(obj.CREFOTORG, font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.PaddingLeft = 10;
                cell.PaddingRight = 10;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("S/ " + string.Format("{0:#,##0.00}", obj.CREMTO), font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.PaddingLeft = 10;
                cell.PaddingRight = 10;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(obj.FECPAG, font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.PaddingLeft = 10;
                cell.PaddingRight = 10;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("Saldo total a pagar", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.PaddingLeft = 10;
                cell.PaddingRight = 10;
                cell.PaddingTop = 10;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("Saldo vencido", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.PaddingLeft = 10;
                cell.PaddingRight = 10;
                cell.PaddingTop = 10;
                table.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.PaddingLeft = 10;
                cell.PaddingRight = 10;
                cell.PaddingTop = 10;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("S/ " + string.Format("{0:#,##0.00}", obj.SALDOPORPAGAR), font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.PaddingLeft = 10;
                cell.PaddingRight = 10;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("S/ " + string.Format("{0:#,##0.00}", obj.SALDOVENCIDO), font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.PaddingLeft = 10;
                cell.PaddingRight = 10;
                table.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                table_general = new PdfPTable(columnWidthGeneral);
                table_general.WidthPercentage = 100;
                table_general.DefaultCell.UseAscender = true;
                table_general.DefaultCell.UseDescender = true;
                table_general.SpacingAfter = 15;

                cell = new PdfPCell(table);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                cell.Padding = 10;
                table_general.AddCell(cell);

                document.Add(table_general);

                parrafo = new Paragraph("CONSOLIDADO DE SALDOS", font_titulo);
                parrafo.Alignment = Element.ALIGN_CENTER;
                parrafo.SpacingAfter = 10;
                document.Add(parrafo);

                float[] columnWidthsX = { 3.5F, 0.2f, 4, 0.5f };
                table = new PdfPTable(columnWidthsX);
                table.WidthPercentage = 60f;
                table.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;
                table.SpacingAfter = 15;

                cell = new PdfPCell(new Phrase("TOTAL A PAGAR", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("S/ " + string.Format("{0:#,##0.00}", obj.TOTAPAGAR), font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("TOTAL PAGADO", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("S/ " + string.Format("{0:#,##0.00}", obj.TOTPAGADO), font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("SALDOS POR PAGAR", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("S/ " + string.Format("{0:#,##0.00}", obj.SALDOPORPAGAR), font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("(1)", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                document.Add(table);

                parrafo = new Paragraph("ENVÍOS GENERADOS PARA DESCUENTO POR PLANILLA AL "+obj.FECHA_ACTUAL, font_texto_bold);
                parrafo.Alignment = Element.ALIGN_LEFT;
                parrafo.SpacingAfter = 10;
                document.Add(parrafo);

                if (cobranza != null)
                {
                    float[] columnWidthsG = { 1 };
                    table = new PdfPTable(columnWidthsG);
                    table.WidthPercentage = 70f;
                    table.DefaultCell.UseAscender = true;
                    table.DefaultCell.UseDescender = true;
                    table.HorizontalAlignment = Element.ALIGN_LEFT;

                    for (int i = 0; i < cobranza.Count; i++)
                    {
                        EstadoCuentaDetEntity det = cobranza[i];
                        cell = new PdfPCell(new Phrase(det.CREESTADO+" "+det.PERIODO, font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.HorizontalAlignment = Element.ALIGN_LEFT;
                        cell.VerticalAlignment = Element.ALIGN_TOP;
                        table.AddCell(cell);
                    }

                    table_general = new PdfPTable(columnWidthGeneral);
                    table_general.WidthPercentage = 100;
                    table_general.DefaultCell.UseAscender = true;
                    table_general.DefaultCell.UseDescender = true;
                    table_general.SpacingAfter = 15;

                    cell = new PdfPCell(table);
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.PaddingTop = 10;
                    cell.PaddingLeft = 10;
                    cell.PaddingBottom = 10;
                    cell.PaddingRight = 100;
                    table_general.AddCell(cell);

                    document.Add(table_general);
                }

                float[] columnWidthsY = { 1 };
                table = new PdfPTable(columnWidthsY);
                table.WidthPercentage = 100f;
                table.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;

                cell = new PdfPCell(new Phrase("IMPORTANTE PARA EL USUARIO", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("(1)", font_texto_bold));
                parrafo.Add(new Chunk(" SALDO POR PAGAR INCLUYE AMORTIZACION, INTERES, GASTOS Y CUOTAS EN PROCESO DE COBRANZAS. ", font_texto));

                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("LAS CUOTAS EN PROCESOS DE COBRANZAS SIGNIFICA QUE HAN SIDO ENVIADAS A DESCONTAR VIA PLANILLA DE HABERES; EN CASO NO FUERAN DESCONTADAS DEBERAN SER CANCELADAS DIRECTAMENTE POR EL DOCENTE.", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("LAS CUOTAS VENCIDAS PODRAN SER ABONADAS EN LAS CAJAS DE NUESTRA OFICINA A NIVEL NACIONAL O EN NUESTRA CUENTA RECAUDADORA DEL BANCO DE CRÉDITO DEL PERÚ", font_texto));
                parrafo.Add(new Chunk(" 193 1405628-0-61", font_texto_bold));

                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                table_general = new PdfPTable(columnWidthGeneral);
                table_general.WidthPercentage = 100;
                table_general.DefaultCell.UseAscender = true;
                table_general.DefaultCell.UseDescender = true;
                table_general.SpacingAfter = 15;

                cell = new PdfPCell(table);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                cell.Padding = 10;
                table_general.AddCell(cell);

                document.Add(table_general);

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