using DocumentosDigitales.Models;
using iTextSharp.text;
using iTextSharp.text.pdf;
using iTextSharp.text.pdf.draw;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web;

namespace DocumentosDigitales
{
    public class DocumentoNotaAbono
    {
        public MemoryStream crearNotaAbono(CreditoEntity credito, List<PagoEntity> pagos, List<CronogramaEntity> cronograma, bool facial = false)
        {
            MemoryStream arrayOutputStream_o = new MemoryStream();
            Document document = new Document(PageSize.A4);
            try
            {
                document.SetMargins(50, 50, 50, 50);
                PdfWriter writer = PdfWriter.GetInstance(document, arrayOutputStream_o);
                HeaderNAPageEvent pageEvent = new HeaderNAPageEvent();
                writer.PageEvent = pageEvent;
                document.Open();

                Font font_titulo = FontFactory.GetFont("Helvetica", 14F, Font.BOLD);
                Font font_subtitulo = FontFactory.GetFont("Helvetica", 10F, Font.BOLD);
                Font font_texto = FontFactory.GetFont("Helvetica", 10F, Font.NORMAL);
                Font font_texto_bold = FontFactory.GetFont("Helvetica", 9F, Font.BOLD);
                Font font_numero = FontFactory.GetFont("Helvetica", 8F, Font.NORMAL);

                Font font_texto_firma = FontFactory.GetFont("Helvetica", 7F, Font.NORMAL);
                Font font_texto_firma_negrita = FontFactory.GetFont("Helvetica", 7F, Font.BOLD);

                String texto = "";
                Paragraph parrafo = new Paragraph("NOTA DE ABONO N°: " + credito.NRONABO, font_titulo);
                parrafo.Alignment=Element.ALIGN_CENTER;
                parrafo.SpacingAfter=15;
                document.Add(parrafo);

                float[] columnWidths_mensaje = { 2, 0.1f, 6 };
                PdfPTable table_a = new PdfPTable(columnWidths_mensaje);
                table_a.WidthPercentage = 100f;
                table_a.DefaultCell.UseAscender = true;
                table_a.DefaultCell.UseDescender = true;
                table_a.SpacingAfter=15;

                // row 1
                PdfPCell cell_a_1_1 = new PdfPCell(new Phrase("Nombres y apellidos", font_texto));
                cell_a_1_1.Border = PdfPCell.NO_BORDER;
                cell_a_1_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_a_1_1.VerticalAlignment = Element.ALIGN_BOTTOM;
                table_a.AddCell(cell_a_1_1);

                PdfPCell cell_a_1_2 = new PdfPCell(new Phrase(":", font_texto));
                cell_a_1_2.Border = PdfPCell.NO_BORDER;
                cell_a_1_2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_a_1_2.VerticalAlignment = Element.ALIGN_BOTTOM;
                table_a.AddCell(cell_a_1_2);

                PdfPCell cell_a_1_3 = new PdfPCell(new Phrase(credito.ASOAPENOM, font_texto));
                cell_a_1_3.Border = PdfPCell.NO_BORDER;
                cell_a_1_3.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_a_1_3.VerticalAlignment = Element.ALIGN_BOTTOM;
                table_a.AddCell(cell_a_1_3);

                //row 2
                PdfPCell cell_a_2_1 = new PdfPCell(new Phrase("DNI", font_texto));
                cell_a_2_1.Border = PdfPCell.NO_BORDER;
                cell_a_2_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_a_2_1.VerticalAlignment = Element.ALIGN_BOTTOM;
                table_a.AddCell(cell_a_2_1);

                PdfPCell cell_a_2_2 = new PdfPCell(new Phrase(":", font_texto));
                cell_a_2_2.Border = PdfPCell.NO_BORDER;
                cell_a_2_2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_a_2_2.VerticalAlignment = Element.ALIGN_BOTTOM;
                table_a.AddCell(cell_a_2_2);

                PdfPCell cell_a_2_3 = new PdfPCell(new Phrase(credito.ASODNI, font_texto));
                cell_a_2_3.Border = PdfPCell.NO_BORDER;
                cell_a_2_3.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_a_2_3.VerticalAlignment = Element.ALIGN_BOTTOM;
                table_a.AddCell(cell_a_2_3);

                //row 3
                PdfPCell cell_a_3_1 = new PdfPCell(new Phrase("Código Modular", font_texto));
                cell_a_3_1.Border = PdfPCell.NO_BORDER;
                cell_a_3_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_a_3_1.VerticalAlignment = Element.ALIGN_BOTTOM;
                table_a.AddCell(cell_a_3_1);

                PdfPCell cell_a_3_2 = new PdfPCell(new Phrase(":", font_texto));
                cell_a_3_2.Border = PdfPCell.NO_BORDER;
                cell_a_3_2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_a_3_2.VerticalAlignment = Element.ALIGN_BOTTOM;
                table_a.AddCell(cell_a_3_2);

                PdfPCell cell = new PdfPCell(new Phrase(credito.ASOCODMOD, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                table_a.AddCell(cell);

                document.Add(table_a);

                parrafo = new Paragraph("CUOTAS AMORTIZADAS DE CRÉDITOS(S)", font_subtitulo);
                LineSeparator line = new LineSeparator();
                line.Offset=-5;
                line.LineWidth=2;
                line.Percentage=45;
                line.Alignment=Element.ALIGN_LEFT;
                parrafo.Add(line);
                document.Add(parrafo);

                texto = "Importe que se abona correspondiente a la cancelación de la(s) cuota(s) de crédito(s) vigente(s) y se detalla(n) a continuación:";
                parrafo = new Paragraph(texto, font_texto);
                parrafo.Alignment=Element.ALIGN_JUSTIFIED;
                parrafo.SpacingAfter=20;
                document.Add(parrafo);

                PdfPTable table_b = new PdfPTable(8);
                table_b.WidthPercentage = 90f;
                table_b.DefaultCell.UseAscender = true;
                table_b.DefaultCell.UseDescender = true;
                table_b.SpacingAfter=10;

                LineDash solid = new SolidLine();
                solid.setLineaWidth(0.7f);

                decimal CREAMORT = 0;
                decimal CREINTERES = 0;
                decimal MONCOBDESGRAV = 0;
                decimal CREFLAT = 0;
                decimal CREMTOCOB = 0;
                decimal TOTAL_CREMTOCOB = 0;
                decimal INT_COMP = 0;
                decimal INT_FIN_PAG_IP = 0;

                int total = 0;
                int contar = 0;
                string CREDID = "xx";
                for (int i = 0; i < pagos.Count; i++)
                {
                    total = total + 1;
                    PagoEntity cre310 = pagos[i];
                    if (!CREDID.Equals(cre310.CREDID))
                    {
                        contar = contar + 1;
                        if (contar != 1)
                        {
                            PdfPCell cell_b_4_1 = new PdfPCell(new Phrase("Sub-Total", font_texto_bold));
                            cell_b_4_1.Border = PdfPCell.NO_BORDER;
                            cell_b_4_1.CellEvent=new CustomBorder(solid, solid, solid, solid);
                            cell_b_4_1.HorizontalAlignment = Element.ALIGN_CENTER;
                            cell_b_4_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                            table_b.AddCell(cell_b_4_1);

                            PdfPCell cell_b_4_2 = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}",CREAMORT), font_texto_bold));
                            cell_b_4_2.Border = PdfPCell.NO_BORDER;
                            cell_b_4_2.PaddingRight=5;
                            cell_b_4_2.CellEvent=new CustomBorder(solid, solid, solid, solid);
                            cell_b_4_2.HorizontalAlignment = Element.ALIGN_RIGHT;
                            cell_b_4_2.VerticalAlignment = Element.ALIGN_MIDDLE;
                            table_b.AddCell(cell_b_4_2);

                            PdfPCell cell_b_4_3 = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}",CREINTERES), font_texto_bold));
                            cell_b_4_3.Border = PdfPCell.NO_BORDER;
                            cell_b_4_3.PaddingRight=5;
                            cell_b_4_3.CellEvent=new CustomBorder(solid, solid, solid, solid);
                            cell_b_4_3.HorizontalAlignment = Element.ALIGN_RIGHT;
                            cell_b_4_3.VerticalAlignment = Element.ALIGN_MIDDLE;
                            table_b.AddCell(cell_b_4_3);

                            cell_b_4_3 = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}",INT_COMP), font_texto_bold));
                            cell_b_4_3.Border = PdfPCell.NO_BORDER;
                            cell_b_4_3.PaddingRight=5;
                            cell_b_4_3.CellEvent=new CustomBorder(solid, solid, solid, solid);
                            cell_b_4_3.HorizontalAlignment = Element.ALIGN_RIGHT;
                            cell_b_4_3.VerticalAlignment = Element.ALIGN_MIDDLE;
                            table_b.AddCell(cell_b_4_3);

                            cell_b_4_3 = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}",INT_FIN_PAG_IP), font_texto_bold));
                            cell_b_4_3.Border = PdfPCell.NO_BORDER;
                            cell_b_4_3.PaddingRight=5;
                            cell_b_4_3.CellEvent=new CustomBorder(solid, solid, solid, solid);
                            cell_b_4_3.HorizontalAlignment = Element.ALIGN_RIGHT;
                            cell_b_4_3.VerticalAlignment = Element.ALIGN_MIDDLE;
                            table_b.AddCell(cell_b_4_3);

                            PdfPCell cell_b_4_4 = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}",MONCOBDESGRAV), font_texto_bold));
                            cell_b_4_4.Border = PdfPCell.NO_BORDER;
                            cell_b_4_4.PaddingRight=5;
                            cell_b_4_4.CellEvent=new CustomBorder(solid, solid, solid, solid);
                            cell_b_4_4.HorizontalAlignment = Element.ALIGN_RIGHT;
                            cell_b_4_4.VerticalAlignment = Element.ALIGN_MIDDLE;
                            table_b.AddCell(cell_b_4_4);

                            PdfPCell cell_b_4_5 = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}",CREFLAT), font_texto_bold));
                            cell_b_4_5.Border = PdfPCell.NO_BORDER;
                            cell_b_4_5.PaddingRight=5;
                            cell_b_4_5.CellEvent=new CustomBorder(solid, solid, solid, solid);
                            cell_b_4_5.HorizontalAlignment = Element.ALIGN_RIGHT;
                            cell_b_4_5.VerticalAlignment = Element.ALIGN_MIDDLE;
                            table_b.AddCell(cell_b_4_5);

                            PdfPCell cell_b_4_6 = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}",CREMTOCOB), font_texto_bold));
                            cell_b_4_6.Border = PdfPCell.NO_BORDER;
                            cell_b_4_6.PaddingRight=5;
                            cell_b_4_6.CellEvent=new CustomBorder(solid, solid, solid, solid);
                            cell_b_4_6.HorizontalAlignment = Element.ALIGN_RIGHT;
                            cell_b_4_6.VerticalAlignment = Element.ALIGN_MIDDLE;
                            table_b.AddCell(cell_b_4_6);
                        }
                        PdfPCell cell_b_x_1 = new PdfPCell();
                        cell_b_x_1.Border = PdfPCell.NO_BORDER;
                        cell_b_x_1.FixedHeight=15;
                        cell_b_x_1.CellEvent=new CustomBorder(null, null, null, null);
                        cell_b_x_1.HorizontalAlignment = Element.ALIGN_LEFT;
                        cell_b_x_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_b_x_1.Colspan=8;
                        table_b.AddCell(cell_b_x_1);
                        //row 1
                        PdfPCell cell_b_1_1 = new PdfPCell(new Phrase("N° CREDITO :" + cre310.CREDID, font_texto_bold));
                        cell_b_1_1.Border = PdfPCell.NO_BORDER;
                        cell_b_1_1.FixedHeight=20;
                        cell_b_1_1.CellEvent=new CustomBorder(solid, null, solid, solid);
                        cell_b_1_1.HorizontalAlignment = Element.ALIGN_LEFT;
                        cell_b_1_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_b_1_1.Colspan=5;
                        cell_b_1_1.PaddingLeft=15;
                        table_b.AddCell(cell_b_1_1);

                        PdfPCell cell_b_1_2 = new PdfPCell(new Phrase("Fecha de Pago: " + credito.CREFOTORG, font_texto_bold));
                        cell_b_1_2.Border = PdfPCell.NO_BORDER;
                        cell_b_1_2.FixedHeight=20;
                        cell_b_1_2.CellEvent=new CustomBorder(null, solid, solid, solid);
                        cell_b_1_2.HorizontalAlignment = Element.ALIGN_RIGHT;
                        cell_b_1_2.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_b_1_2.Colspan=3;
                        cell_b_1_2.PaddingRight=15;
                        table_b.AddCell(cell_b_1_2);

                        //row 2
                        PdfPCell cell_b_2_1 = new PdfPCell(new Phrase("N° Cuota", font_texto_bold));
                        cell_b_2_1.Border = PdfPCell.NO_BORDER;
                        cell_b_2_1.CellEvent=new CustomBorder(solid, solid, solid, solid);
                        cell_b_2_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_b_2_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_b.AddCell(cell_b_2_1);

                        PdfPCell cell_b_2_2 = new PdfPCell(new Phrase("Amortización", font_texto_bold));
                        cell_b_2_2.Border = PdfPCell.NO_BORDER;
                        cell_b_2_2.CellEvent=new CustomBorder(solid, solid, solid, solid);
                        cell_b_2_2.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_b_2_2.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_b.AddCell(cell_b_2_2);

                        PdfPCell cell_b_2_3 = new PdfPCell(new Phrase("Interese", font_texto_bold));
                        cell_b_2_3.Border = PdfPCell.NO_BORDER;
                        cell_b_2_3.CellEvent=new CustomBorder(solid, solid, solid, solid);
                        cell_b_2_3.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_b_2_3.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_b.AddCell(cell_b_2_3);

                        cell_b_2_3 = new PdfPCell(new Phrase("Interes Compensatorio", font_texto_bold));
                        cell_b_2_3.Border = PdfPCell.NO_BORDER;
                        cell_b_2_3.CellEvent=new CustomBorder(solid, solid, solid, solid);
                        cell_b_2_3.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_b_2_3.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_b.AddCell(cell_b_2_3);

                        cell_b_2_3 = new PdfPCell(new Phrase("Interes Proceso", font_texto_bold));
                        cell_b_2_3.Border = PdfPCell.NO_BORDER;
                        cell_b_2_3.CellEvent=new CustomBorder(solid, solid, solid, solid);
                        cell_b_2_3.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_b_2_3.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_b.AddCell(cell_b_2_3);

                        PdfPCell cell_b_2_4 = new PdfPCell(new Phrase("Fondo Desgravamen", font_texto_bold));
                        cell_b_2_4.Border = PdfPCell.NO_BORDER;
                        cell_b_2_4.CellEvent=new CustomBorder(solid, solid, solid, solid);
                        cell_b_2_4.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_b_2_4.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_b.AddCell(cell_b_2_4);

                        PdfPCell cell_b_2_5 = new PdfPCell(new Phrase("Comisión", font_texto_bold));
                        cell_b_2_5.Border = PdfPCell.NO_BORDER;
                        cell_b_2_5.CellEvent=new CustomBorder(solid, solid, solid, solid);
                        cell_b_2_5.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_b_2_5.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_b.AddCell(cell_b_2_5);

                        PdfPCell cell_b_2_6 = new PdfPCell(new Phrase("Cuota", font_texto_bold));
                        cell_b_2_6.Border = PdfPCell.NO_BORDER;
                        cell_b_2_6.CellEvent=new CustomBorder(solid, solid, solid, solid);
                        cell_b_2_6.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_b_2_6.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_b.AddCell(cell_b_2_6);

                        CREDID = cre310.CREDID;
                        CREAMORT = 0;
                        CREINTERES = 0;
                        MONCOBDESGRAV = 0;
                        CREFLAT = 0;
                        CREMTOCOB = 0;
                        INT_FIN_PAG_IP = 0;
                        INT_COMP = 0;
                    }

                    PdfPCell cell_b_3_1 = new PdfPCell(new Phrase(""+Convert.ToInt32(cre310.CRECUOTA), font_numero));
                    cell_b_3_1.Border = PdfPCell.NO_BORDER;
                    cell_b_3_1.CellEvent=new CustomBorder(solid, solid, solid, solid);
                    cell_b_3_1.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell_b_3_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_b.AddCell(cell_b_3_1);

                    PdfPCell cell_b_3_2 = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}",cre310.CREAMORT), font_numero));
                    cell_b_3_2.PaddingRight=5;
                    cell_b_3_2.Border = PdfPCell.NO_BORDER;
                    cell_b_3_2.CellEvent=new CustomBorder(solid, solid, solid, solid);
                    cell_b_3_2.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell_b_3_2.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_b.AddCell(cell_b_3_2);

                    PdfPCell cell_b_3_3 = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}",cre310.CREINTERES), font_numero));
                    cell_b_3_3.PaddingRight=5;
                    cell_b_3_3.Border = PdfPCell.NO_BORDER;
                    cell_b_3_3.CellEvent=new CustomBorder(solid, solid, solid, solid);
                    cell_b_3_3.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell_b_3_3.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_b.AddCell(cell_b_3_3);

                    cell_b_3_3 = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}",cre310.CREINTERES-cre310.INT_FIN_PAG_IP), font_numero));
                    cell_b_3_3.PaddingRight=5;
                    cell_b_3_3.Border = PdfPCell.NO_BORDER;
                    cell_b_3_3.CellEvent=new CustomBorder(solid, solid, solid, solid);
                    cell_b_3_3.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell_b_3_3.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_b.AddCell(cell_b_3_3);

                    cell_b_3_3 = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}",cre310.INT_FIN_PAG_IP), font_numero));
                    cell_b_3_3.PaddingRight=5;
                    cell_b_3_3.Border = PdfPCell.NO_BORDER;
                    cell_b_3_3.CellEvent=new CustomBorder(solid, solid, solid, solid);
                    cell_b_3_3.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell_b_3_3.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_b.AddCell(cell_b_3_3);

                    PdfPCell cell_b_3_4 = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}",cre310.MONCOBDESGRAV), font_numero));
                    cell_b_3_4.PaddingRight=5;
                    cell_b_3_4.Border = PdfPCell.NO_BORDER;
                    cell_b_3_4.CellEvent=new CustomBorder(solid, solid, solid, solid);
                    cell_b_3_4.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell_b_3_4.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_b.AddCell(cell_b_3_4);

                    PdfPCell cell_b_3_5 = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}",cre310.CREFLAT), font_numero));
                    cell_b_3_5.PaddingRight=5;
                    cell_b_3_5.Border = PdfPCell.NO_BORDER;
                    cell_b_3_5.CellEvent=new CustomBorder(solid, solid, solid, solid);
                    cell_b_3_5.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell_b_3_5.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_b.AddCell(cell_b_3_5);

                    PdfPCell cell_b_3_6 = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}",cre310.CREMTOCOB), font_numero));
                    cell_b_3_6.PaddingRight=5;
                    cell_b_3_6.Border = PdfPCell.NO_BORDER;
                    cell_b_3_6.CellEvent=new CustomBorder(solid, solid, solid, solid);
                    cell_b_3_6.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell_b_3_6.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_b.AddCell(cell_b_3_6);

                    CREAMORT = CREAMORT+cre310.CREAMORT;
                    CREINTERES = CREINTERES+cre310.CREINTERES;
                    MONCOBDESGRAV = MONCOBDESGRAV+cre310.MONCOBDESGRAV;
                    CREFLAT = CREFLAT+cre310.CREFLAT;
                    CREMTOCOB = CREMTOCOB+cre310.CREMTOCOB;
                    TOTAL_CREMTOCOB = TOTAL_CREMTOCOB+cre310.CREMTOCOB;
                    INT_COMP = INT_COMP+cre310.CREINTERES-cre310.INT_FIN_PAG_IP;
                    INT_FIN_PAG_IP = INT_FIN_PAG_IP+cre310.INT_FIN_PAG_IP;
                }
                cell = new PdfPCell(new Phrase("Sub-Total", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent=new CustomBorder(solid, solid, solid, solid);
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_b.AddCell(cell);

                cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}",CREAMORT), font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.PaddingRight=5;
                cell.CellEvent=new CustomBorder(solid, solid, solid, solid);
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_b.AddCell(cell);

                cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}",CREINTERES), font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.PaddingRight=5;
                cell.CellEvent=new CustomBorder(solid, solid, solid, solid);
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_b.AddCell(cell);

                cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}",INT_COMP), font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.PaddingRight=5;
                cell.CellEvent=new CustomBorder(solid, solid, solid, solid);
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_b.AddCell(cell);

                cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}",INT_FIN_PAG_IP), font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.PaddingRight=5;
                cell.CellEvent=new CustomBorder(solid, solid, solid, solid);
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_b.AddCell(cell);

                cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}",MONCOBDESGRAV), font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.PaddingRight=5;
                cell.CellEvent=new CustomBorder(solid, solid, solid, solid);
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_b.AddCell(cell);

                cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}",CREFLAT), font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.PaddingRight=5;
                cell.CellEvent=new CustomBorder(solid, solid, solid, solid);
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_b.AddCell(cell);

                cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}",CREMTOCOB), font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.PaddingRight=5;
                cell.CellEvent=new CustomBorder(solid, solid, solid, solid);
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_b.AddCell(cell);
                document.Add(table_b);

                //TOTAL CUOTAS AMORTIZADAS 
                PdfPTable table_c = new PdfPTable(1);
                table_c.WidthPercentage = 90f;
                table_c.DefaultCell.UseAscender = true;
                table_c.DefaultCell.UseDescender = true;
                table_c.SpacingAfter=10;

                PdfPCell cell_c_1_1 = new PdfPCell(new Phrase("MONTO TOTAL DE CUOTAS AMORTIZADAS :       S/ " + string.Format("{0:#,##0.00}",TOTAL_CREMTOCOB), font_subtitulo));
                cell_c_1_1.Border = PdfPCell.NO_BORDER;
                cell_c_1_1.FixedHeight=20;
                cell_c_1_1.CellEvent=new CustomBorder(solid, solid, solid, solid);
                cell_c_1_1.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_c_1_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_c.AddCell(cell_c_1_1);

                document.Add(table_c);


                if (cronograma != null && cronograma.Count > 0)
                {
                    texto = "CUOTAS EN PROCESO DE COBRANZA";
                    parrafo = new Paragraph(texto, font_subtitulo);
                    parrafo.Alignment=Element.ALIGN_LEFT;
                    document.Add(parrafo);

                    texto = "Importe correspondiente a la(s) cuota(s) en proceso de cobranza y se detalla(n) a continuación:";
                    parrafo = new Paragraph(texto, font_texto);
                    parrafo.Alignment=Element.ALIGN_JUSTIFIED;
                    parrafo.SpacingAfter=20;
                    document.Add(parrafo);

                    PdfPTable table_d = new PdfPTable(4);
                    table_d.WidthPercentage = 100f;
                    table_d.DefaultCell.UseAscender = true;
                    table_d.DefaultCell.UseDescender = true;
                    table_d.SpacingAfter=10;

                    PdfPCell cell_d_1_1 = new PdfPCell(new Phrase("Código Crédito", font_texto_bold));
                    cell_d_1_1.Border = PdfPCell.NO_BORDER;
                    cell_d_1_1.CellEvent=new CustomBorder(solid, solid, solid, solid);
                    cell_d_1_1.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell_d_1_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_d.AddCell(cell_d_1_1);

                    PdfPCell cell_d_1_2 = new PdfPCell(new Phrase("N° Cuota", font_texto_bold));
                    cell_d_1_2.Border = PdfPCell.NO_BORDER;
                    cell_d_1_2.CellEvent=new CustomBorder(solid, solid, solid, solid);
                    cell_d_1_2.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell_d_1_2.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_d.AddCell(cell_d_1_2);

                    PdfPCell cell_d_1_3 = new PdfPCell(new Phrase("Fecha Vencimiento", font_texto_bold));
                    cell_d_1_3.Border = PdfPCell.NO_BORDER;
                    cell_d_1_3.CellEvent=new CustomBorder(solid, solid, solid, solid);
                    cell_d_1_3.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell_d_1_3.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_d.AddCell(cell_d_1_3);

                    PdfPCell cell_d_1_4 = new PdfPCell(new Phrase("Cuota a Pagar", font_texto_bold));
                    cell_d_1_4.Border = PdfPCell.NO_BORDER;
                    cell_d_1_4.CellEvent=new CustomBorder(solid, solid, solid, solid);
                    cell_d_1_4.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell_d_1_4.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_d.AddCell(cell_d_1_4);

                    decimal CREMTO = 0;

                    for (int i = 0; i < cronograma.Count; i++)
                    {
                        CronogramaEntity cre302 = cronograma[i];
                        PdfPCell cell_d_2_1 = new PdfPCell(new Phrase(cre302.CREDID, font_numero));
                        cell_d_2_1.Border = PdfPCell.NO_BORDER;
                        cell_d_2_1.CellEvent=new CustomBorder(solid, solid, solid, solid);
                        cell_d_2_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_d_2_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_d.AddCell(cell_d_2_1);

                        PdfPCell cell_d_2_2 = new PdfPCell(new Phrase(""+ Convert.ToInt32(cre302.CRECUOTA), font_numero));
                        cell_d_2_2.Border = PdfPCell.NO_BORDER;
                        cell_d_2_2.CellEvent=new CustomBorder(solid, solid, solid, solid);
                        cell_d_2_2.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_d_2_2.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_d.AddCell(cell_d_2_2);

                        PdfPCell cell_d_2_3 = new PdfPCell(new Phrase(cre302.CREFVEN, font_numero));
                        cell_d_2_3.Border = PdfPCell.NO_BORDER;
                        cell_d_2_3.CellEvent=new CustomBorder(solid, solid, solid, solid);
                        cell_d_2_3.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_d_2_3.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_d.AddCell(cell_d_2_3);

                        PdfPCell cell_d_2_4 = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}",cre302.CREMTO), font_numero));
                        cell_d_2_4.Border = PdfPCell.NO_BORDER;
                        cell_d_2_4.CellEvent=new CustomBorder(solid, solid, solid, solid);
                        cell_d_2_4.HorizontalAlignment = Element.ALIGN_RIGHT;
                        cell_d_2_4.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_d.AddCell(cell_d_2_4);

                        CREMTO = CREMTO + cre302.CREMTO;
                    }
                    document.Add(table_d);
                    PdfPTable table_e = new PdfPTable(1);
                    table_e.WidthPercentage = 90f;
                    table_e.DefaultCell.UseAscender = true;
                    table_e.DefaultCell.UseDescender = true;

                    PdfPCell cell_e_1_1 = new PdfPCell(new Phrase("MONTO TOTAL DE CUOTAS EN PROCESO DE COBRANZA :       S/ " + string.Format("{0:#,##0.00}",CREMTO), font_subtitulo));
                    cell_e_1_1.Border = PdfPCell.NO_BORDER;
                    cell_e_1_1.FixedHeight=20;
                    cell_e_1_1.CellEvent=new CustomBorder(solid, solid, solid, solid);
                    cell_e_1_1.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell_e_1_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_e.AddCell(cell_e_1_1);

                    document.Add(table_e);
                }

                texto = "Cárguese a la cuenta del Número de Crédito: " + credito.CREDID + " el monto total de cuotas amortizadas.\n";
                parrafo = new Paragraph(texto, font_texto);
                parrafo.Alignment=Element.ALIGN_JUSTIFIED;
                parrafo.SpacingAfter=5;
                parrafo.Leading=14f;
                document.Add(parrafo);

                texto = "Declaro conocer los términos de la presente nota de abono.\n";
                parrafo = new Paragraph(texto, font_texto);
                parrafo.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo.SpacingAfter = 5;
                parrafo.Leading = 14f;
                document.Add(parrafo);

                texto = "El monto total de las cuotas en proceso de cobranza será devuelto a la cuenta del Banco de la Nación N°"+
                    credito.ASONCTA + " (cuenta registrada en el maestro de asociados) de mi titularidad, cuando estas sean abonadas a " +
                    "la Derrama Magisterial. En caso de que el abono no sea efectuado, Derrama Magisterial no se verá obligado "+
                    "a realizar ninguna devolución ni tendrá responsabilidad por el descuento realizado en la planilla.";
                parrafo = new Paragraph(texto, font_texto);
                parrafo.Alignment=Element.ALIGN_JUSTIFIED;
                parrafo.SpacingAfter = 5;
                parrafo.Leading = 14f;
                document.Add(parrafo);

                texto = "El crédito generará intereses en proceso, que es el importe que debe pagar el docente, desde el día de efectuado el desembolso del crédito, hasta el día en que se inicie el pago de la primera cuota, según el cronograma de pago inicial.\n";
                parrafo = new Paragraph(texto, font_texto);
                parrafo.Alignment=Element.ALIGN_JUSTIFIED;
                parrafo.SpacingBefore=5;
                parrafo.SpacingAfter=10;
                parrafo.Leading=14f;
                document.Add(parrafo);


                if (!facial)
                {
                    float[] columnWidths_x = { 3, 1 };

                    PdfPTable table = new PdfPTable(columnWidths_x);
                    table.WidthPercentage = 70f;
                    table.DefaultCell.UseAscender = true;
                    table.DefaultCell.UseDescender = true;
                    table.SpacingBefore = 10;

                    cell = new PdfPCell(new Phrase("FIRMA Y HUELLA DACTILAR DEL DOCENTE", font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    cell.Colspan = 2;
                    table.AddCell(cell);

                    cell = new PdfPCell();
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    cell.FixedHeight = 50;
                    table.AddCell(cell);

                    cell = new PdfPCell();
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    cell.FixedHeight = 50;
                    table.AddCell(cell);

                    cell = new PdfPCell(new Phrase(credito.ASOAPENOM + "\nDNI:" + credito.ASODNI, font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    cell.Colspan = 2;
                    table.AddCell(cell);

                    document.Add(table);
                }
                else
                {
                    Image image = null;
                    if (credito.FOTO != null)
                    {
                        image = Image.GetInstance(credito.FOTO);
                        image.ScaleToFit(50, 200);
                    }

                    float[] column_widths = { 3, 1 };
                    PdfPTable table_imagen = new PdfPTable(column_widths);
                    table_imagen.WidthPercentage = 100f;
                    table_imagen.DefaultCell.UseAscender = true;
                    table_imagen.DefaultCell.UseDescender = true;

                    cell = new PdfPCell(new Phrase("FIRMA ELECTRÓNICA", font_texto_firma_negrita));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, null, solid, null);
                    table_imagen.AddCell(cell);

                    if (image != null)
                    {
                        cell = new PdfPCell(image);
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(null, solid, solid, solid);
                        cell.Rowspan = 5;
                        cell.Padding = 2;
                        table_imagen.AddCell(cell);
                    }
                    else
                    {
                        cell = new PdfPCell();
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(null, solid, solid, solid);
                        cell.Rowspan = 5;
                        cell.Padding = 2;
                        table_imagen.AddCell(cell);
                    }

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
                    PdfPTable table = new PdfPTable(columnWidths_firma);
                    table.WidthPercentage = 100;
                    table.DefaultCell.UseAscender = true;
                    table.DefaultCell.UseDescender = true;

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