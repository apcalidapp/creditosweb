using iTextSharp.text;
using iTextSharp.text.pdf;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class DocumentoPlanillaAdministraviaEconomica
    {
        public MemoryStream crearDocumento(ReportePlanillaEntity obj)
        {
            MemoryStream arrayOutputStream_o = new MemoryStream();
            Document document = new Document(PageSize.A4.Rotate());
            try
            {
                LineDash solid = new SolidLine();
                solid.setLineaWidth(0.7f);

                document.SetMargins(20, 20, 10, 10);
                PdfWriter writer = PdfWriter.GetInstance(document, arrayOutputStream_o);
                document.Open();

                Font font_titulo = FontFactory.GetFont("Helvetica", 12F, Font.BOLD);
                Font font_texto = FontFactory.GetFont("Helvetica", 9F, Font.NORMAL);
                Font font_texto_cursiva = FontFactory.GetFont("Helvetica", 10F, Font.ITALIC);
                Font font_texto_cursiva_9 = FontFactory.GetFont("Helvetica", 9F, Font.ITALIC);
                Font font_texto_firma = FontFactory.GetFont("Helvetica", 7F, Font.NORMAL);
                Font font_texto_firma_negrita = FontFactory.GetFont("Helvetica", 7F, Font.BOLD);

                Font font_texto_bold = FontFactory.GetFont("Helvetica", 9F, Font.BOLD);
                Font font_texto_9 = FontFactory.GetFont("Helvetica", 9F, Font.NORMAL);

                Font font_Datos = FontFactory.GetFont("Helvetica", 9F, Font.NORMAL);
                Font font_Datos_bold = FontFactory.GetFont("Helvetica", 9F, Font.BOLD);
                Font font_Datos_Dir = FontFactory.GetFont("Helvetica", 7F, Font.NORMAL);


                Paragraph parrafo = new Paragraph("PLANILLA DE DATOS ADMINISTRATIVOS Y ECONÓMICOS", font_titulo);
                parrafo.Alignment = Element.ALIGN_CENTER;
                parrafo.SpacingAfter = 10;
                parrafo.SpacingBefore = 2;
                document.Add(parrafo);

                float[] columnWidths = { 1, 0.1f, 5 };
                PdfPTable table = new PdfPTable(columnWidths);
                table.WidthPercentage = 100f;
                table.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;

                PdfPCell cell = new PdfPCell(new Phrase("DNI", font_texto));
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

                cell = new PdfPCell(new Phrase("Docente", font_texto));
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

                float[] column_Widths = { 1, 1, 1, 1, 1, 1, 1 };
                table = new PdfPTable(column_Widths);
                table.WidthPercentage = 100f;
                table.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;
                table.SpacingBefore = 20;

                if (obj.INFORMACIONE != null && obj.INFORMACIONE.Count() > 0)
                {

                    for (int i=0;i< obj.INFORMACIONE.Count;i++)
                    {
                        var info = obj.INFORMACIONE[i];
                        cell = new PdfPCell(new Phrase(info.INFORMACION, i==0?font_texto_bold:font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                        cell.HorizontalAlignment = i==0?Element.ALIGN_CENTER: Element.ALIGN_LEFT;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell.BackgroundColor = i == 0 ? new BaseColor(222, 222, 222):null;
                        table.AddCell(cell);

                        cell = new PdfPCell(new Phrase(info.PERIODO1, i == 0 ? font_texto_bold : font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                        cell.HorizontalAlignment = i == 0 ? Element.ALIGN_CENTER : Element.ALIGN_LEFT;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell.BackgroundColor = i == 0 ? new BaseColor(222, 222, 222) : null;
                        table.AddCell(cell);

                        cell = new PdfPCell(new Phrase(info.PERIODO2, i == 0 ? font_texto_bold : font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                        cell.HorizontalAlignment = i == 0 ? Element.ALIGN_CENTER : Element.ALIGN_LEFT;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell.BackgroundColor = i == 0 ? new BaseColor(222, 222, 222) : null;
                        table.AddCell(cell);

                        cell = new PdfPCell(new Phrase(info.PERIODO3, i == 0 ? font_texto_bold : font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                        cell.HorizontalAlignment = i == 0 ? Element.ALIGN_CENTER : Element.ALIGN_LEFT;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell.BackgroundColor = i == 0 ? new BaseColor(222, 222, 222) : null;
                        table.AddCell(cell);

                        cell = new PdfPCell(new Phrase(info.PERIODO4, i == 0 ? font_texto_bold : font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                        cell.HorizontalAlignment = i == 0 ? Element.ALIGN_CENTER : Element.ALIGN_LEFT;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell.BackgroundColor = i == 0 ? new BaseColor(222, 222, 222) : null;
                        table.AddCell(cell);

                        cell = new PdfPCell(new Phrase(info.PERIODO5, i == 0 ? font_texto_bold : font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                        cell.HorizontalAlignment = i == 0 ? Element.ALIGN_CENTER : Element.ALIGN_LEFT;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell.BackgroundColor = i == 0 ? new BaseColor(222, 222, 222) : null;
                        table.AddCell(cell);

                        cell = new PdfPCell(new Phrase(info.PERIODO6, i == 0 ? font_texto_bold : font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                        cell.HorizontalAlignment = i == 0 ? Element.ALIGN_CENTER : Element.ALIGN_LEFT;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell.BackgroundColor = i == 0 ? new BaseColor(222, 222, 222) : null;
                        table.AddCell(cell);
                    }
                }

                document.Add(table);

                if (obj.CONCEPTOS != null && obj.CONCEPTOS.Count > 0)
                {
                    table = new PdfPTable(column_Widths);
                    table.WidthPercentage = 100f;
                    table.DefaultCell.UseAscender = true;
                    table.DefaultCell.UseDescender = true;
                    table.SpacingBefore = 20;

                    cell = new PdfPCell(new Phrase("HABERES", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    cell.BackgroundColor =  new BaseColor(222, 222, 222);
                    cell.Colspan = 7;
                    table.AddCell(cell);

                    ReportePlanillaConceptoEntity ingreso = new ReportePlanillaConceptoEntity()
                    {
                        INFORMACION = "TOTAL",
                        PERIODO1 = 0,
                        PERIODO2 = 0,
                        PERIODO3 = 0,
                        PERIODO4 = 0,
                        PERIODO5 = 0,
                        PERIODO6 = 0
                    };

                    foreach (var concepto in obj.CONCEPTOS)
                    {
                        if (concepto.TIPO.Equals("I"))
                        {
                            ingreso.PERIODO1 = ingreso.PERIODO1 + ObjectUtil.GetDecimal(concepto.PERIODO1);
                            ingreso.PERIODO2 = ingreso.PERIODO2 + ObjectUtil.GetDecimal(concepto.PERIODO2);
                            ingreso.PERIODO3 = ingreso.PERIODO3 + ObjectUtil.GetDecimal(concepto.PERIODO3);
                            ingreso.PERIODO4 = ingreso.PERIODO4 + ObjectUtil.GetDecimal(concepto.PERIODO4);
                            ingreso.PERIODO5 = ingreso.PERIODO5 + ObjectUtil.GetDecimal(concepto.PERIODO5);
                            ingreso.PERIODO6 = ingreso.PERIODO6 + ObjectUtil.GetDecimal(concepto.PERIODO6);
                            cell = new PdfPCell(new Phrase(concepto.INFORMACION, font_texto));
                            cell.Border = PdfPCell.NO_BORDER;
                            cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                            cell.HorizontalAlignment = Element.ALIGN_LEFT;
                            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                            table.AddCell(cell);

                            cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", concepto.PERIODO1), font_texto));
                            cell.Border = PdfPCell.NO_BORDER;
                            cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                            cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                            table.AddCell(cell);

                            cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", concepto.PERIODO2), font_texto));
                            cell.Border = PdfPCell.NO_BORDER;
                            cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                            cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                            table.AddCell(cell);

                            cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", concepto.PERIODO3), font_texto));
                            cell.Border = PdfPCell.NO_BORDER;
                            cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                            cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                            table.AddCell(cell);

                            cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", concepto.PERIODO4), font_texto));
                            cell.Border = PdfPCell.NO_BORDER;
                            cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                            cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                            table.AddCell(cell);

                            cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", concepto.PERIODO5), font_texto));
                            cell.Border = PdfPCell.NO_BORDER;
                            cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                            cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                            table.AddCell(cell);

                            cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", concepto.PERIODO6), font_texto));
                            cell.Border = PdfPCell.NO_BORDER;
                            cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                            cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                            table.AddCell(cell);
                        }
                    }

                    cell = new PdfPCell(new Phrase(ingreso.INFORMACION, font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    cell.BackgroundColor = new BaseColor(222, 222, 222);
                    table.AddCell(cell);

                    cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", ingreso.PERIODO1), font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    cell.BackgroundColor = new BaseColor(222, 222, 222);
                    table.AddCell(cell);

                    cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", ingreso.PERIODO2), font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    cell.BackgroundColor = new BaseColor(222, 222, 222);
                    table.AddCell(cell);

                    cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", ingreso.PERIODO3), font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    cell.BackgroundColor = new BaseColor(222, 222, 222);
                    table.AddCell(cell);

                    cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", ingreso.PERIODO4), font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    cell.BackgroundColor = new BaseColor(222, 222, 222);
                    table.AddCell(cell);

                    cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", ingreso.PERIODO5), font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    cell.BackgroundColor = new BaseColor(222, 222, 222);
                    table.AddCell(cell);

                    cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", ingreso.PERIODO6), font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    cell.BackgroundColor = new BaseColor(222, 222, 222);
                    table.AddCell(cell);

                    document.Add(table);

                    table = new PdfPTable(column_Widths);
                    table.WidthPercentage = 100f;
                    table.DefaultCell.UseAscender = true;
                    table.DefaultCell.UseDescender = true;
                    table.SpacingBefore = 20;

                    cell = new PdfPCell(new Phrase("DESCUENTOS", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    cell.BackgroundColor = new BaseColor(222, 222, 222);
                    cell.Colspan = 7;
                    table.AddCell(cell);

                    ReportePlanillaConceptoEntity descuento = new ReportePlanillaConceptoEntity()
                    {
                        INFORMACION = "TOTAL",
                        PERIODO1 = 0,
                        PERIODO2 = 0,
                        PERIODO3 = 0,
                        PERIODO4 = 0,
                        PERIODO5 = 0,
                        PERIODO6 = 0
                    };
                    foreach (var concepto in obj.CONCEPTOS)
                    {
                        if (concepto.TIPO.Equals("D"))
                        {
                            descuento.PERIODO1 = descuento.PERIODO1 + ObjectUtil.GetDecimal(concepto.PERIODO1);
                            descuento.PERIODO2 = descuento.PERIODO2 + ObjectUtil.GetDecimal(concepto.PERIODO2);
                            descuento.PERIODO3 = descuento.PERIODO3 + ObjectUtil.GetDecimal(concepto.PERIODO3);
                            descuento.PERIODO4 = descuento.PERIODO4 + ObjectUtil.GetDecimal(concepto.PERIODO4);
                            descuento.PERIODO5 = descuento.PERIODO5 + ObjectUtil.GetDecimal(concepto.PERIODO5);
                            descuento.PERIODO6 = descuento.PERIODO6 + ObjectUtil.GetDecimal(concepto.PERIODO6);

                            cell = new PdfPCell(new Phrase(concepto.INFORMACION, font_texto));
                            cell.Border = PdfPCell.NO_BORDER;
                            cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                            cell.HorizontalAlignment = Element.ALIGN_LEFT;
                            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                            table.AddCell(cell);

                            cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", concepto.PERIODO1), font_texto));
                            cell.Border = PdfPCell.NO_BORDER;
                            cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                            cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                            table.AddCell(cell);

                            cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", concepto.PERIODO2), font_texto));
                            cell.Border = PdfPCell.NO_BORDER;
                            cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                            cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                            table.AddCell(cell);

                            cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", concepto.PERIODO3), font_texto));
                            cell.Border = PdfPCell.NO_BORDER;
                            cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                            cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                            table.AddCell(cell);

                            cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", concepto.PERIODO4), font_texto));
                            cell.Border = PdfPCell.NO_BORDER;
                            cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                            cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                            table.AddCell(cell);

                            cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", concepto.PERIODO5), font_texto));
                            cell.Border = PdfPCell.NO_BORDER;
                            cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                            cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                            table.AddCell(cell);

                            cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", concepto.PERIODO6), font_texto));
                            cell.Border = PdfPCell.NO_BORDER;
                            cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                            cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                            table.AddCell(cell);
                        }
                    }
                    cell = new PdfPCell(new Phrase(descuento.INFORMACION, font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    cell.BackgroundColor = new BaseColor(222, 222, 222);
                    table.AddCell(cell);

                    cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", descuento.PERIODO1), font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    cell.BackgroundColor = new BaseColor(222, 222, 222);
                    table.AddCell(cell);

                    cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", descuento.PERIODO2), font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    cell.BackgroundColor = new BaseColor(222, 222, 222);
                    table.AddCell(cell);

                    cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", descuento.PERIODO3), font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    cell.BackgroundColor = new BaseColor(222, 222, 222);
                    table.AddCell(cell);

                    cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", descuento.PERIODO4), font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    cell.BackgroundColor = new BaseColor(222, 222, 222);
                    table.AddCell(cell);

                    cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", descuento.PERIODO5), font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    cell.BackgroundColor = new BaseColor(222, 222, 222);
                    table.AddCell(cell);

                    cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", descuento.PERIODO6), font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    cell.BackgroundColor = new BaseColor(222, 222, 222);
                    table.AddCell(cell);

                    document.Add(table);

                    table = new PdfPTable(column_Widths);
                    table.WidthPercentage = 100f;
                    table.DefaultCell.UseAscender = true;
                    table.DefaultCell.UseDescender = true;
                    table.SpacingBefore = 20;

                    ReportePlanillaConceptoEntity liquido = new ReportePlanillaConceptoEntity()
                    {
                        INFORMACION = "LIQUIDO",
                        PERIODO1 = ingreso.PERIODO1 - descuento.PERIODO1,
                        PERIODO2 = ingreso.PERIODO2 - descuento.PERIODO2,
                        PERIODO3 = ingreso.PERIODO3 - descuento.PERIODO3,
                        PERIODO4 = ingreso.PERIODO4 - descuento.PERIODO4,
                        PERIODO5 = ingreso.PERIODO5 - descuento.PERIODO5,
                        PERIODO6 = ingreso.PERIODO6 - descuento.PERIODO6
                    };

                    cell = new PdfPCell(new Phrase(liquido.INFORMACION, font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    cell.BackgroundColor = new BaseColor(222, 222, 222);
                    table.AddCell(cell);

                    cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", liquido.PERIODO1), font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    cell.BackgroundColor = new BaseColor(222, 222, 222);
                    table.AddCell(cell);

                    cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", liquido.PERIODO2), font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    cell.BackgroundColor = new BaseColor(222, 222, 222);
                    table.AddCell(cell);

                    cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", liquido.PERIODO3), font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    cell.BackgroundColor = new BaseColor(222, 222, 222);
                    table.AddCell(cell);

                    cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", liquido.PERIODO4), font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    cell.BackgroundColor = new BaseColor(222, 222, 222);
                    table.AddCell(cell);

                    cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", liquido.PERIODO5), font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    cell.BackgroundColor = new BaseColor(222, 222, 222);
                    table.AddCell(cell);

                    cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", liquido.PERIODO6), font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    cell.BackgroundColor = new BaseColor(222, 222, 222);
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