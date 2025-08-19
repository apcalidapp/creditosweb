using iTextSharp.text;
using iTextSharp.text.pdf;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web.UI.WebControls;


namespace DocumentosDigitalesService.Models
{
    public class DocumentoInformeDesembolso
    {

        readonly log4net.ILog log = log4net.LogManager.GetLogger(
          System.Reflection.MethodBase.GetCurrentMethod().DeclaringType);

        public MemoryStream CrearInformeDesembolso(List<InformeDesembolsoCab> cabecera, List<InformeDesembolsoDet> detalles)
        {
            MemoryStream arrayOutputStream_o = new MemoryStream();
            Document document = new Document(PageSize.A4);

            try
            {
                
                document.SetMargins(40, 40, 15, 10);
                PdfWriter writer = PdfWriter.GetInstance(document, arrayOutputStream_o);
                HeaderPAPageEventV2 pageEvent = new HeaderPAPageEventV2();
                writer.PageEvent = pageEvent;
                document.Open();
                BaseColor color = new BaseColor(0, 0, 0);
                Font font_titulo = FontFactory.GetFont("Helvetica", 10F, Font.BOLD, color);
                Font font_subtitulo = FontFactory.GetFont("Helvetica", 10F, Font.BOLD, color);
                Font font_texto = FontFactory.GetFont("Helvetica", 10F, Font.NORMAL);
                Font font_texto_informacion = FontFactory.GetFont("Helvetica", 7F, Font.ITALIC);
                Font font_texto_min = FontFactory.GetFont("Helvetica", 5F, Font.NORMAL);
                Font font_texto_blanco = FontFactory.GetFont("Helvetica", 8F, Font.NORMAL, BaseColor.WHITE);
                Font font_texto_bold = FontFactory.GetFont("Helvetica", 10F, Font.BOLD);

                ILineDash solid = new SolidLine();
                solid.setColor(0, 0, 0);

    
                float[] columnWidths_t = { 1 };
                PdfPTable table_t = new PdfPTable(columnWidths_t);
                table_t.WidthPercentage = 85;
                table_t.DefaultCell.UseAscender = true;
                table_t.DefaultCell.UseDescender = true;
                table_t.SpacingBefore = 10;

                PdfPCell cell_t_1 = new PdfPCell(new Phrase("MEMORANDO N° " + cabecera[0].NUMINF + "-"+ cabecera[0].CREANO + "-DM-GCR", font_titulo));
                cell_t_1.Border = PdfPCell.NO_BORDER;
                cell_t_1.CellEvent = new CustomBorder(null, null, solid, null);
                cell_t_1.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_t_1.VerticalAlignment = Element.ALIGN_CENTER;
                cell_t_1.PaddingTop = 10;
                table_t.AddCell(cell_t_1);
                document.Add(table_t);

                

                float[] columnWidths = {1,1,4};
                PdfPTable table_1 = new PdfPTable(columnWidths);
                table_1.WidthPercentage = 85;
                table_1.DefaultCell.UseAscender = true;
                table_1.DefaultCell.UseDescender = true;
                table_1.DefaultCell.FixedHeight = 15f;
                table_1.SpacingBefore = 15;

                PdfPCell cell_p_1 = new PdfPCell(new Phrase("A", font_texto_bold));
                cell_p_1.Border = PdfPCell.NO_BORDER;
                cell_p_1.CellEvent = new CustomBorder(null, null, null, null);
                cell_p_1.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_p_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_p_1.PaddingTop = 10;
                table_1.AddCell(cell_p_1);


                PdfPCell cell_p_2 = new PdfPCell(new Phrase(":", font_texto_bold));
                cell_p_2.Border = PdfPCell.NO_BORDER;
                cell_p_2.CellEvent = new CustomBorder(null, null, null, null);
                cell_p_2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_p_2.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_p_1.PaddingTop = 10;
                table_1.AddCell(cell_p_2);

                PdfPCell cell_p_3 = new PdfPCell(new Phrase(cabecera[0].NOMAPE, font_texto_bold));
                cell_p_3.Border = PdfPCell.NO_BORDER;
                cell_p_3.CellEvent = new CustomBorder(null, null, null, null);
                cell_p_3.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_p_3.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_p_1.PaddingTop = 10;
                table_1.AddCell(cell_p_3);


                PdfPCell cell_p_2_1 = new PdfPCell(new Phrase("", font_texto_bold));
                cell_p_2_1.Border = PdfPCell.NO_BORDER;
                cell_p_2_1.CellEvent = new CustomBorder(null, null, null, null);
                cell_p_2_1.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_p_2_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                
                table_1.AddCell(cell_p_2_1);
                

                PdfPCell cell_p_2_2 = new PdfPCell(new Phrase("", font_texto_bold));
                cell_p_2_2.Border = PdfPCell.NO_BORDER;
                cell_p_2_2.CellEvent = new CustomBorder(null, null, null, null);
                cell_p_2_2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_p_2_2.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_1.AddCell(cell_p_2_2);

                PdfPCell cell_p_2_3 = new PdfPCell(new Phrase(cabecera[0].NOMCAR, font_texto));
                cell_p_2_3.Border = PdfPCell.NO_BORDER;
                cell_p_2_3.CellEvent = new CustomBorder(null, null, null, null);
                cell_p_2_3.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_p_2_3.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_1.AddCell(cell_p_2_3);

                PdfPCell cell_p_3_1 = new PdfPCell(new Phrase("ASUNTO", font_texto_bold));
                cell_p_3_1.Border = PdfPCell.NO_BORDER;
                cell_p_3_1.CellEvent = new CustomBorder(null, null, null, null);
                cell_p_3_1.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_p_3_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_p_3_1.PaddingTop = 10;
                table_1.AddCell(cell_p_3_1);


                PdfPCell cell_p_3_2 = new PdfPCell(new Phrase(":", font_texto_bold));
                cell_p_3_2.Border = PdfPCell.NO_BORDER;
                cell_p_3_2.CellEvent = new CustomBorder(null, null, null, null);
                cell_p_3_2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_p_3_2.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_p_3_2.PaddingTop = 10;
                table_1.AddCell(cell_p_3_2);

                PdfPCell cell_p_3_3 = new PdfPCell(new Phrase("OFICIOS DE DESEMBOLSO", font_texto_bold));
                cell_p_3_3.Border = PdfPCell.NO_BORDER;
                cell_p_3_3.CellEvent = new CustomBorder(null, null, null, null);
                cell_p_3_3.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_p_3_3.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_p_3_3.PaddingTop = 10;
                table_1.AddCell(cell_p_3_3);


                PdfPCell cell_p_4_1 = new PdfPCell(new Phrase("FECHA", font_texto_bold));
                cell_p_4_1.Border = PdfPCell.NO_BORDER;
                cell_p_4_1.CellEvent = new CustomBorder(null, null, null, solid);
                cell_p_4_1.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_p_4_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_p_4_1.PaddingTop = 10;
                cell_p_4_1.PaddingBottom = 15;
                table_1.AddCell(cell_p_4_1);


                PdfPCell cell_p_4_2 = new PdfPCell(new Phrase(":", font_texto_bold));
                cell_p_4_2.Border = PdfPCell.NO_BORDER;
                cell_p_4_2.CellEvent = new CustomBorder(null, null, null, solid);
                cell_p_4_2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_p_4_2.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_p_4_2.PaddingTop = 10;
                cell_p_4_2.PaddingBottom = 15;
                table_1.AddCell(cell_p_4_2);

                PdfPCell cell_p_4_3 = new PdfPCell(new Phrase("Jesús María, " + cabecera[0].FECINF.ToLower(), font_texto));
                cell_p_4_3.Border = PdfPCell.NO_BORDER;
                cell_p_4_3.CellEvent = new CustomBorder(null, null, null, solid);
                cell_p_4_3.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_p_4_3.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_p_4_3.PaddingTop = 10;
                cell_p_4_3.PaddingBottom = 15;
                table_1.AddCell(cell_p_4_3);

                     
                document.Add(table_1);


                float[] columnWidths_1 = { 1 };
                PdfPTable table_2 = new PdfPTable(columnWidths_1);
                table_2.WidthPercentage = 85;
                table_2.DefaultCell.UseAscender = true;
                table_2.DefaultCell.UseDescender = true;
                table_2.SpacingBefore = 10;

                PdfPCell cell_p2_1 = new PdfPCell(new Phrase("Mediante la presente se informa el envío de los oficios de desembolso conforme a la lista adjunta según detalle, con la finalidad de proceder con la programación de pago de los mismos.", font_texto_bold));
                cell_p2_1.Border = PdfPCell.NO_BORDER;
                cell_p2_1.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell_p2_1.VerticalAlignment = Element.ALIGN_JUSTIFIED;
                cell_p2_1.PaddingTop = 5;
                table_2.AddCell(cell_p2_1);
                document.Add(table_2);

                //----------------------------------------------
                float[] widths_ci = {1,1,1,1};
                PdfPTable table_Tipo = new PdfPTable(widths_ci);
                table_Tipo.WidthPercentage=85;
                table_Tipo.DefaultCell.UseAscender = true;
                table_Tipo.DefaultCell.UseDescender = true;
                table_Tipo.SpacingBefore = 2;
                      

                for (int i = 0; i < cabecera.Count; i++)
                {
                    InformeDesembolsoCab detallec = cabecera[i];

                    if (detallec.TIPDESEID != null)
                    {
                        PdfPCell cell_T_0 = new PdfPCell(new Phrase(" ", font_texto_bold));
                        cell_T_0.Border = PdfPCell.NO_BORDER;
                        cell_T_0.CellEvent = new CustomBorder(null, null, null, null);
                        cell_T_0.HorizontalAlignment = Element.ALIGN_LEFT;
                        cell_T_0.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_T_0.Padding = 5;
                        cell_T_0.Colspan = 4;
                        table_Tipo.AddCell(cell_T_0);


                        PdfPCell cell_T = new PdfPCell(new Phrase(detallec.TIPDESEDES + " COD " +detallec.TIPDESEID, font_texto_bold));
                        cell_T.Border = PdfPCell.NO_BORDER;
                        cell_T.CellEvent = new CustomBorder(solid, solid, solid, solid);
                        cell_T.HorizontalAlignment = Element.ALIGN_LEFT;
                        cell_T.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_T.Colspan = 4;                    
                        table_Tipo.AddCell(cell_T);
         

                        PdfPCell cell_d_1 = new PdfPCell(new Phrase("FECHA", font_texto_bold));
                        cell_d_1.Border = PdfPCell.NO_BORDER;
                        cell_d_1.CellEvent = new CustomBorder(solid, solid, solid, solid);
                        table_Tipo.AddCell(cell_d_1);

                        PdfPCell cell_d_2 = new PdfPCell(new Phrase("N° OFICIO", font_texto_bold));
                        cell_d_2.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_d_2.VerticalAlignment = Element.ALIGN_CENTER;
                        cell_d_2.Border = PdfPCell.NO_BORDER;
                        cell_d_2.CellEvent = new CustomBorder(solid, solid, solid, solid);
                        table_Tipo.AddCell(cell_d_2);

                        PdfPCell cell_d_3 = new PdfPCell(new Phrase("N° OPERACIONES", font_texto_bold));
                        cell_d_3.HorizontalAlignment = Element.ALIGN_RIGHT;
                        cell_d_3.VerticalAlignment = Element.ALIGN_RIGHT;
                        cell_d_3.CellEvent = new CustomBorder(solid, solid, solid, solid);
                        cell_d_3.Border = PdfPCell.NO_BORDER;
                        table_Tipo.AddCell(cell_d_3);

                        PdfPCell cell_d_4 = new PdfPCell(new Phrase("MONTO", font_texto_bold));
                        cell_d_4.HorizontalAlignment = Element.ALIGN_RIGHT;
                        cell_d_4.VerticalAlignment = Element.ALIGN_RIGHT;
                        cell_d_4.CellEvent = new CustomBorder(solid, solid, solid, solid);
                        cell_d_4.Border = PdfPCell.NO_BORDER;
                        table_Tipo.AddCell(cell_d_4);                   


                                var detallesfiltrado = detalles.Where(A => A.TIPDESEID == detallec.TIPDESEID).ToList();


                                for (int j = 0; j < detallesfiltrado.Count; j++)
                                {
                                    InformeDesembolsoDet detalle = detallesfiltrado[j];
                                    if (detalle.TIPDESEDES != null && detalle.CODOFICIO != null)
                                    {
               

                                        PdfPCell cell_dt_1 = new PdfPCell(new Phrase(detalle.FREG, font_texto));
                                        cell_dt_1.Border = PdfPCell.NO_BORDER;
                                        cell_dt_1.HorizontalAlignment = Element.ALIGN_LEFT;
                                        cell_dt_1.VerticalAlignment = Element.ALIGN_LEFT;
                                        cell_dt_1.CellEvent = new CustomBorder(solid, solid, solid, solid);
                                        table_Tipo.AddCell(cell_dt_1);

                                        PdfPCell cell_dt_2 = new PdfPCell(new Phrase(detalle.NOFID, font_texto));
                                        cell_dt_2.Border = PdfPCell.NO_BORDER;
                                        cell_dt_2.HorizontalAlignment = Element.ALIGN_CENTER;
                                        cell_dt_2.VerticalAlignment = Element.ALIGN_CENTER;
                                        cell_dt_2.CellEvent = new CustomBorder(solid, solid, solid, solid);
                                        table_Tipo.AddCell(cell_dt_2);

                                        PdfPCell cell_dt_3 = new PdfPCell(new Phrase(detalle.MOV_TOT, font_texto));
                                        cell_dt_3.Border = PdfPCell.NO_BORDER;
                                        cell_dt_3.HorizontalAlignment = Element.ALIGN_RIGHT;
                                        cell_dt_3.VerticalAlignment = Element.ALIGN_RIGHT;
                                        cell_dt_3.CellEvent = new CustomBorder(solid, solid, solid, solid);
                                        table_Tipo.AddCell(cell_dt_3);

                                        PdfPCell cell_dt_4 = new PdfPCell(new Phrase(string.Format("S/ {0:#,##0.00}", detalle.MONTOTOT), font_texto));
                                        cell_dt_4.Border = PdfPCell.NO_BORDER;
                                        cell_dt_4.HorizontalAlignment = Element.ALIGN_RIGHT;
                                        cell_dt_4.VerticalAlignment = Element.ALIGN_RIGHT;
                                        cell_dt_4.CellEvent = new CustomBorder(solid, solid, solid, solid);
                                        table_Tipo.AddCell(cell_dt_4);

                                    }

                            
                                }
                        



                     }

                    PdfPCell cell_TO = new PdfPCell(new Phrase("TOTALES ", font_texto_bold));
                    cell_TO.Border = PdfPCell.NO_BORDER;
                    cell_TO.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell_TO.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell_TO.VerticalAlignment = Element.ALIGN_CENTER;
                    //cell_TO.Colspan = 4;
                    table_Tipo.AddCell(cell_TO);

                    PdfPCell cell_TOFI = new PdfPCell(new Phrase(detallec.CANTIDAD_OFICIOS, font_texto_bold));
                    cell_TOFI.Border = PdfPCell.NO_BORDER;
                    cell_TOFI.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell_TOFI.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell_TOFI.VerticalAlignment = Element.ALIGN_CENTER;
                    //cell_TOFI.Colspan = 4;
                    table_Tipo.AddCell(cell_TOFI);

                    PdfPCell cell_TOPE = new PdfPCell(new Phrase(detallec.CANTIDAD_OPERACIONES, font_texto_bold));
                    cell_TOPE.Border = PdfPCell.NO_BORDER;
                    cell_TOPE.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell_TOPE.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell_TOPE.VerticalAlignment = Element.ALIGN_RIGHT;
                    //cell_TOPE.Colspan = 4;
                    table_Tipo.AddCell(cell_TOPE);

                    PdfPCell cell_TT = new PdfPCell(new Phrase(string.Format("S/ {0:#,##0.00}", detallec.MONTOTOT), font_texto_bold));
                    cell_TT.Border = PdfPCell.NO_BORDER;
                    cell_TT.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell_TT.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell_TT.VerticalAlignment = Element.ALIGN_RIGHT;
                    //cell_TT.Colspan = 4;
                    table_Tipo.AddCell(cell_TT);


                }

                document.Add(table_Tipo);

                //----------------------------------------------

                float[] columnWidths_to = { 2,2,2,2};
                PdfPTable table_to = new PdfPTable(columnWidths_to);
                table_to.WidthPercentage = 85;
                table_to.DefaultCell.UseAscender = true;
                table_to.DefaultCell.UseDescender = true;
                table_to.SpacingBefore = 10;

                PdfPCell cell_f_0 = new PdfPCell(new Phrase("TOTAL OFICIOS :", font_texto_bold));
                cell_f_0.Border = PdfPCell.NO_BORDER;
                cell_f_0.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_f_0.VerticalAlignment = Element.ALIGN_LEFT;
                table_to.AddCell(cell_f_0);

                PdfPCell cell_f_00 = new PdfPCell(new Phrase(cabecera[0].CANTIDAD_REGISTROS, font_texto_bold));
                cell_f_00.Border = PdfPCell.NO_BORDER;
                cell_f_00.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_f_00.VerticalAlignment = Element.ALIGN_LEFT;
                table_to.AddCell(cell_f_00);

                PdfPCell cell_f_000 = new PdfPCell(new Phrase("MONTO TOTAL: ", font_texto_bold));
                cell_f_000.Border = PdfPCell.NO_BORDER;
                cell_f_000.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_f_000.VerticalAlignment = Element.ALIGN_LEFT;
                table_to.AddCell(cell_f_000);

                PdfPCell cell_f_0000 = new PdfPCell(new Phrase(string.Format("S/ {0:#,##0.00}", cabecera[0].MONTOT), font_texto_bold));
                cell_f_0000.Border = PdfPCell.NO_BORDER;
                cell_f_0000.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_f_0000.VerticalAlignment = Element.ALIGN_LEFT;
                table_to.AddCell(cell_f_0000);

                document.Add(table_to);

               //----------------------------------------------

                float[] columnWidths_f = { 2,2,2,1 };
                PdfPTable table_f = new PdfPTable(columnWidths_f);
                table_f.WidthPercentage = 85;
                table_f.DefaultCell.UseAscender = true;
                table_f.DefaultCell.UseDescender = true;
                table_f.SpacingBefore = 30;

                PdfPCell cell_f_1 = new PdfPCell(new Phrase("Atentamente,", font_texto_bold));
                cell_f_1.Border = PdfPCell.NO_BORDER;
                cell_f_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_f_1.VerticalAlignment = Element.ALIGN_LEFT;
                cell_f_1.Colspan = 4;
                cell_f_1.PaddingBottom = 10;
                table_f.AddCell(cell_f_1);


                PdfPCell cell_f_2 = new PdfPCell(new Phrase(" ", font_texto_bold));
                cell_f_2.Border = PdfPCell.NO_BORDER;
                cell_f_2.CellEvent = new CustomBorder(null, null, null, null);
                cell_f_2.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_f_2.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_f_2.FixedHeight = 50;
                cell_f_2.Colspan = 4;
                table_f.AddCell(cell_f_2);


                PdfPCell cell_f_3 = new PdfPCell(new Phrase(" ", font_texto_bold));
                cell_f_3.Border = PdfPCell.NO_BORDER;
                cell_f_3.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_f_3.VerticalAlignment = Element.ALIGN_LEFT;
                cell_f_3.FixedHeight = 50;
                cell_f_3.Colspan = 2;
                table_f.AddCell(cell_f_3);

                PdfPCell cell_f_6 = new PdfPCell(new Phrase("FIRMA GERENCIA DE CRÉDITOS", font_texto_bold));
                cell_f_6.Border = PdfPCell.NO_BORDER;
                cell_f_6.CellEvent = new CustomBorder(null, null, solid, null);
                cell_f_6.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_f_6.VerticalAlignment = Element.ALIGN_CENTER;
                cell_f_1.PaddingBottom = 20;
                cell_f_6.Colspan = 2;
                table_f.AddCell(cell_f_6);

                document.Add(table_f);

                document.Close();

            }
            catch (Exception ex)
            {
                log.Info(ex.Message);
                if (document != null)
                    document.Close();
            }
            return arrayOutputStream_o;

        }



    }

    
}