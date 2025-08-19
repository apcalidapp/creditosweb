using iTextSharp.text.pdf;
using iTextSharp.text;
using System;
using System.IO;
using System.Linq;

namespace DocumentosDigitales.Models
{
    public class DocumentoReporteCentralRiesgo
    {
        public MemoryStream crearDocumento(ReporteCentralRiesgoEntity obj)
        {
            MemoryStream arrayOutputStream_o = new MemoryStream();
            Document document = new Document(PageSize.A4);
            try
            {
                LineDash solid = new SolidLine();
                solid.setLineaWidth(0.7f);

                document.SetMargins(20, 20, 10, 10);
                PdfWriter writer = PdfWriter.GetInstance(document, arrayOutputStream_o);
                HeaderReporteCentralRiesgoPageEvent pageEvent = new HeaderReporteCentralRiesgoPageEvent();
                writer.PageEvent = pageEvent;
                document.Open();

                Font font_titulo = FontFactory.GetFont("Helvetica", 12F, Font.BOLD);
                Font font_texto = FontFactory.GetFont("Helvetica", 10F, Font.NORMAL);
                Font font_texto_cursiva = FontFactory.GetFont("Helvetica", 10F, Font.ITALIC);
                Font font_texto_cursiva_9 = FontFactory.GetFont("Helvetica", 9F, Font.ITALIC);
                Font font_texto_firma = FontFactory.GetFont("Helvetica", 7F, Font.NORMAL);
                Font font_texto_firma_negrita = FontFactory.GetFont("Helvetica", 7F, Font.BOLD);

                Font font_texto_bold = FontFactory.GetFont("Helvetica", 10F, Font.BOLD);
                Font font_texto_9 = FontFactory.GetFont("Helvetica", 9F, Font.NORMAL);

                Font font_Datos = FontFactory.GetFont("Helvetica", 9F, Font.NORMAL);
                Font font_Datos_bold = FontFactory.GetFont("Helvetica", 9F, Font.BOLD);
                Font font_Datos_Dir = FontFactory.GetFont("Helvetica", 7F, Font.NORMAL);


                Paragraph parrafo = new Paragraph("REPORTE CENTRAL DE RIESGO DE CRÉDITO", font_titulo);
                parrafo.Alignment = Element.ALIGN_CENTER;
                parrafo.SpacingAfter = 10;
                parrafo.SpacingBefore = 2;
                document.Add(parrafo);

                float[] columnWidths = { 2, 0.1f, 5 };
                PdfPTable table = new PdfPTable(columnWidths);
                table.WidthPercentage = 100f;
                table.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;

                PdfPCell cell = new PdfPCell(new Phrase("Fecha de reporte", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(obj.FECREP, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("Fuente", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(obj.FUENTE, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("Tipo de documento", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(obj.TIPO_DOCUMENTO, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("Documento identidad", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(obj.ASODNI, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("Apellidos y nombres", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(obj.ASOAPENOM, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                document.Add(table);

                parrafo = new Paragraph("REGISTRO CREDITICIO CONSOLIDADO", font_texto_bold);
                parrafo.Alignment = Element.ALIGN_LEFT;
                parrafo.SpacingAfter = 10;
                parrafo.SpacingBefore = 2;
                document.Add(parrafo);

                float[] column_Widths = { 1, 1, 1, 1, 1, 1, 1 };
                table = new PdfPTable(column_Widths);
                table.WidthPercentage = 100f;
                table.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;

                cell = new PdfPCell(new Phrase("Fecha de reporte", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("Cant. Entidades", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("NORMAL", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("PROBLEMAS POTENCIALES", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("DEFICIENTE", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("DUDOSO", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("PÉRDIDA", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table.AddCell(cell);

                if (obj.DEUDASBS != null && obj.DEUDASBS.Count() > 0)
                {
                    foreach (var deuda in obj.DEUDASBS)
                    {
                        cell = new PdfPCell(new Phrase(deuda.FECREP, font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                        cell.HorizontalAlignment = Element.ALIGN_LEFT;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table.AddCell(cell);

                        cell = new PdfPCell(new Phrase(Convert.ToInt32(deuda.CANENTREP).ToString(), font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table.AddCell(cell);

                        cell = new PdfPCell(new Phrase(string.Format("{0:#,##0}%", deuda.PORNOR), font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table.AddCell(cell);

                        cell = new PdfPCell(new Phrase(string.Format("{0:#,##0}%", deuda.PORCPP), font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table.AddCell(cell);

                        cell = new PdfPCell(new Phrase(string.Format("{0:#,##0}%", deuda.PORDEF), font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table.AddCell(cell);

                        cell = new PdfPCell(new Phrase(string.Format("{0:#,##0}%", deuda.PORDUD), font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table.AddCell(cell);

                        cell = new PdfPCell(new Phrase(string.Format("{0:#,##0}%", deuda.PORPER), font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table.AddCell(cell);
                    }
                }
                else
                {
                    cell = new PdfPCell(new Phrase("No existe información para mostrar", font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    cell.Colspan = 7;
                    table.AddCell(cell);
                }

                document.Add(table);

                parrafo = new Paragraph("DEUDA DIRECTA POR ENTIDAD REPORTANTE", font_texto_bold);
                parrafo.Alignment = Element.ALIGN_LEFT;
                parrafo.SpacingAfter = 10;
                parrafo.SpacingBefore = 2;
                document.Add(parrafo);

                float[] column_Widths2 = { 1, 4, 1.5f, 1.8f };
                table = new PdfPTable(column_Widths2);
                table.WidthPercentage = 100f;
                table.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;

                cell = new PdfPCell(new Phrase("CÓDIGO", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("ENTIDAD", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("CALIFICACIÓN", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("SALDO", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table.AddCell(cell);

                if (obj.ENTIDADES != null && obj.ENTIDADES.Count() > 0)
                {
                    decimal total_deuda = 0;
                    foreach (var entidad in obj.ENTIDADES)
                    {
                        cell = new PdfPCell(new Phrase(entidad.CODENT, font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                        cell.HorizontalAlignment = Element.ALIGN_LEFT;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table.AddCell(cell);

                        cell = new PdfPCell(new Phrase(entidad.NOMENTBAN, font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                        cell.HorizontalAlignment = Element.ALIGN_LEFT;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table.AddCell(cell);

                        cell = new PdfPCell(new Phrase(entidad.CLASIFICACION, font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                        cell.HorizontalAlignment = Element.ALIGN_LEFT;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table.AddCell(cell);

                        cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", entidad.TOTDEU), font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                        cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table.AddCell(cell);

                        total_deuda = total_deuda + entidad.TOTDEU;
                    }

                    cell = new PdfPCell();
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    cell.Colspan = 3;
                    table.AddCell(cell);

                    cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", total_deuda), font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table.AddCell(cell);
                }
                else
                {
                    cell = new PdfPCell(new Phrase("No existe información para mostrar", font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    cell.Colspan= 4;
                    table.AddCell(cell);
                }
                document.Add(table);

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