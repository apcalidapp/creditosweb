using iTextSharp.text;
using iTextSharp.text.pdf;
using log4net.Repository.Hierarchy;
using System;
using System.Collections.Generic;
using System.IO;
using System.Web.UI.DataVisualization.Charting;
using System.Web.UI.WebControls;


namespace DocumentosDigitalesService.Models
{
    public class DocumentoAceptacionExpediente
    {
        readonly log4net.ILog log = log4net.LogManager.GetLogger(
          System.Reflection.MethodBase.GetCurrentMethod().DeclaringType

      );

        public MemoryStream CrearDocumentoAceptacionExpediente(List<AceptacionDetalle> detalles, bool flag)
        {
            MemoryStream arrayOutputStream_o = new MemoryStream();
            MemoryStream arrayOutputStream_e = new MemoryStream();
            Document document = new Document(PageSize.A4);
            try
            {
                document.SetMargins(40, 40, 15, 15);
                PdfWriter writer = PdfWriter.GetInstance(document, arrayOutputStream_o);
                PreCabecera ObjCabecera = new PreCabecera();
                ObjCabecera.FECHA = detalles[0].FECHA;
                ObjCabecera.HORA = detalles[0].HORA;
                HeaderNAPageEventV5 pageEvent = new HeaderNAPageEventV5(ObjCabecera);
                writer.PageEvent = pageEvent;                
                document.Open();

                BaseColor color = new BaseColor(0, 53, 153);
                Font font_titulo = FontFactory.GetFont("Helvetica", 11F, Font.BOLD, color);
                Font font_subtitulo = FontFactory.GetFont("Helvetica", 10F, Font.BOLD, color);
                Font font_texto = FontFactory.GetFont("Helvetica", 7F, Font.NORMAL);
                Font font_texto_informacion = FontFactory.GetFont("Helvetica", 7F, Font.ITALIC);
                Font font_texto_min = FontFactory.GetFont("Helvetica", 5F, Font.NORMAL);
                Font font_texto_blanco = FontFactory.GetFont("Helvetica", 8F, Font.NORMAL, BaseColor.WHITE);
                Font font_texto_bold = FontFactory.GetFont("Helvetica", 7F, Font.BOLD);


                Paragraph parrafo = new Paragraph("\n", font_titulo);
                parrafo.Alignment = Element.ALIGN_CENTER;
                document.Add(parrafo);
                
                parrafo = new Paragraph("PROCESO DE ACEPTACION DE EXPEDIENTE", font_titulo);
                parrafo.Alignment = Element.ALIGN_CENTER;
                document.Add(parrafo);
                //parrafo = new Paragraph("\n\n", font_titulo);
                //parrafo.Alignment = Element.ALIGN_CENTER;
                //document.Add(parrafo);
                parrafo.SpacingAfter = 45;
                

                ILineDash solid = new SolidLine();
                solid.setColor(0, 53, 153);

                //parrafo = new Paragraph("2. DATOS LABORALES", font_titulo);
                //parrafo.Alignment = Element.ALIGN_LEFT;
                //document.Add(parrafo);

                float[] widths_laboral = { 2.7f, 0.1f, 1.5f, 1.5f, 2f, 0.1f, 2.8f };
                PdfPTable table_laboral = new PdfPTable(widths_laboral);
                table_laboral.WidthPercentage = 100;
                table_laboral.DefaultCell.UseAscender = true;
                table_laboral.DefaultCell.UseDescender = true;
                table_laboral.SpacingBefore = 10;

                PdfPCell cell_l_1_1 = new PdfPCell(new Phrase("TIPO DE BENEFICIO", font_texto_bold)); 
                cell_l_1_1.Border = PdfPCell.NO_BORDER;
                cell_l_1_1.CellEvent = new CustomBorder(solid, null, solid, null);
                cell_l_1_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_l_1_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_l_1_1.PaddingLeft = 10;
                table_laboral.AddCell(cell_l_1_1);

                PdfPCell cell_l_1_2 = new PdfPCell(new Phrase(":", font_texto_bold));
                cell_l_1_2.Border = PdfPCell.NO_BORDER;
                cell_l_1_2.CellEvent = new CustomBorder(null, null, solid, null);
                cell_l_1_2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_l_1_2.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_laboral.AddCell(cell_l_1_2);

                PdfPCell cell_l_1_3 = new PdfPCell(new Phrase(detalles[0].BENEFDES, font_texto));
                cell_l_1_3.Border = PdfPCell.NO_BORDER;
                cell_l_1_3.CellEvent = new CustomBorder(null, null, solid, null);
                cell_l_1_3.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_l_1_3.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_l_1_3.Colspan = 2;
                table_laboral.AddCell(cell_l_1_3);

                PdfPCell cell_l_1_4 = new PdfPCell(new Phrase("", font_texto_bold));
                cell_l_1_4.Border = PdfPCell.NO_BORDER;
                cell_l_1_4.CellEvent = new CustomBorder(null, null, solid, null);
                cell_l_1_4.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_l_1_4.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_laboral.AddCell(cell_l_1_4);

                PdfPCell cell_l_1_5 = new PdfPCell(new Phrase("", font_texto_bold));
                cell_l_1_5.Border = PdfPCell.NO_BORDER;
                cell_l_1_5.CellEvent = new CustomBorder(null, null, solid, null);
                cell_l_1_5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_l_1_5.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_laboral.AddCell(cell_l_1_5);

                PdfPCell cell_l_1_6 = new PdfPCell(new Phrase("", font_texto));
                cell_l_1_6.Border = PdfPCell.NO_BORDER;
                cell_l_1_6.CellEvent = new CustomBorder(null, solid, solid, null);
                cell_l_1_6.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_l_1_6.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_laboral.AddCell(cell_l_1_6);

                PdfPCell cell_l_2_1 = new PdfPCell(new Phrase("DOCENTE", font_texto_bold));
                cell_l_2_1.Border = PdfPCell.NO_BORDER;
                cell_l_2_1.CellEvent = new CustomBorder(solid, null, null, null);
                cell_l_2_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_l_2_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_l_2_1.PaddingLeft = 10;
                table_laboral.AddCell(cell_l_2_1);

                PdfPCell cell_l_2_2 = new PdfPCell(new Phrase(":", font_texto_bold));
                cell_l_2_2.Border = PdfPCell.NO_BORDER;
                cell_l_2_2.CellEvent = new CustomBorder(null, null, null, null);
                cell_l_2_2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_l_2_2.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_laboral.AddCell(cell_l_2_2);

                PdfPCell cell_l_2_3 = new PdfPCell(new Phrase(detalles[0].ASOAPENOM, font_texto));
                cell_l_2_3.Border = PdfPCell.NO_BORDER;
                cell_l_2_3.CellEvent = new CustomBorder(null, solid, null, null);
                cell_l_2_3.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_l_2_3.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_l_2_3.Colspan = 5;
                table_laboral.AddCell(cell_l_2_3);

                PdfPCell cell_l_3_1 = new PdfPCell(new Phrase("DNI", font_texto_bold));
                cell_l_3_1.Border = PdfPCell.NO_BORDER;
                cell_l_3_1.CellEvent = new CustomBorder(solid, null, null, null);
                cell_l_3_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_l_3_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_l_3_1.PaddingLeft = 10;
                table_laboral.AddCell(cell_l_3_1);

                PdfPCell cell_l_3_2 = new PdfPCell(new Phrase(":", font_texto_bold));
                cell_l_3_2.Border = PdfPCell.NO_BORDER;
                cell_l_3_2.CellEvent = new CustomBorder(null, null, null, null);
                cell_l_3_2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_l_3_2.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_laboral.AddCell(cell_l_3_2);

                PdfPCell cell_l_3_3 = new PdfPCell(new Phrase(detalles[0].ASODNI, font_texto));
                cell_l_3_3.Border = PdfPCell.NO_BORDER;
                cell_l_3_3.CellEvent = new CustomBorder(null, solid, null, null);
                cell_l_3_3.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_l_3_3.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_l_3_3.Colspan = 5;
                table_laboral.AddCell(cell_l_3_3);

                PdfPCell cell_l_4_1 = new PdfPCell(new Phrase("EXPEDIENTE VERIFICADO POR", font_texto_bold));
                cell_l_4_1.Border = PdfPCell.NO_BORDER;
                cell_l_4_1.CellEvent = new CustomBorder(solid, null, null, null);
                cell_l_4_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_l_4_1.VerticalAlignment = Element.ALIGN_TOP;
                cell_l_4_1.PaddingLeft = 10;
                table_laboral.AddCell(cell_l_4_1);

                PdfPCell cell_l_4_2 = new PdfPCell(new Phrase(":", font_texto_bold));
                cell_l_4_2.Border = PdfPCell.NO_BORDER;
                cell_l_4_2.CellEvent = new CustomBorder(null, null, null, null);
                cell_l_4_2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_l_4_2.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_laboral.AddCell(cell_l_4_2);

                PdfPCell cell_l_4_3 = new PdfPCell(new Phrase(detalles[0].NOMBRE_VERI, font_texto));
                cell_l_4_3.Border = PdfPCell.NO_BORDER;
                cell_l_4_3.CellEvent = new CustomBorder(null, solid, null, null);
                cell_l_4_3.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_l_4_3.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_l_4_3.Colspan = 5;
                table_laboral.AddCell(cell_l_4_3);


                PdfPCell cell_l_5_1 = new PdfPCell(new Phrase("FECHA DE ACEPTACION", font_texto_bold));
                cell_l_5_1.Border = PdfPCell.NO_BORDER;
                cell_l_5_1.CellEvent = new CustomBorder(solid, null, null, solid);
                cell_l_5_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_l_5_1.VerticalAlignment = Element.ALIGN_TOP;
                cell_l_5_1.PaddingLeft = 10;
                table_laboral.AddCell(cell_l_5_1);

                PdfPCell cell_l_5_2 = new PdfPCell(new Phrase(":", font_texto_bold));
                cell_l_5_2.Border = PdfPCell.NO_BORDER;
                cell_l_5_2.CellEvent = new CustomBorder(null, null, null, solid);
                cell_l_5_2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_l_5_2.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_laboral.AddCell(cell_l_5_2);

                PdfPCell cell_l_5_3 = new PdfPCell(new Phrase(detalles[0].FEC_VERI_ACEPTA, font_texto));
                cell_l_5_3.Border = PdfPCell.NO_BORDER;
                cell_l_5_3.CellEvent = new CustomBorder(null,solid, null, solid);
                cell_l_5_3.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_l_5_3.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_l_5_3.Colspan = 5;
                table_laboral.AddCell(cell_l_5_3);
                document.Add(table_laboral);


                //parrafo = new Paragraph("2. DATOS LABORALES", font_titulo);
                //parrafo.Alignment = Element.ALIGN_LEFT;
                //document.Add(parrafo);

                float[] widths_detalle = { 2.8f, 0.5f };
                PdfPTable table_detalle = new PdfPTable(widths_detalle);
                table_detalle.WidthPercentage = 100;
                table_detalle.DefaultCell.UseAscender = true;
                table_detalle.DefaultCell.UseDescender = true;

                table_detalle.SpacingBefore = 15;

                PdfPCell celld_l_1_1 = new PdfPCell(new Phrase("1.- TIPO DE SOLICITUD Y FIRMA", font_texto_bold));
                celld_l_1_1.Border = PdfPCell.NO_BORDER;
                celld_l_1_1.CellEvent = new CustomBorder(solid, null, solid, solid);
                celld_l_1_1.HorizontalAlignment = Element.ALIGN_LEFT;
                celld_l_1_1.VerticalAlignment = Element.ALIGN_MIDDLE;                
                celld_l_1_1.PaddingLeft = 10;
                table_detalle.AddCell(celld_l_1_1);

                PdfPCell celld_l_1_2 = new PdfPCell(new Phrase("", font_texto));
                celld_l_1_2.Border = PdfPCell.NO_BORDER;
                celld_l_1_2.CellEvent = new CustomBorder(solid, solid, solid, solid);
                celld_l_1_2.HorizontalAlignment = Element.ALIGN_CENTER;
                celld_l_1_2.VerticalAlignment = Element.ALIGN_CENTER;                
                table_detalle.AddCell(celld_l_1_2);
 
                PdfPCell celld_l_2_1 = new PdfPCell(new Phrase("2.- REQUISITOS COMPLETOS", font_texto_bold));
                celld_l_2_1.Border = PdfPCell.NO_BORDER;
                celld_l_2_1.CellEvent = new CustomBorder(solid, null, null, null);
                celld_l_2_1.HorizontalAlignment = Element.ALIGN_LEFT;
                celld_l_2_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                celld_l_2_1.PaddingLeft = 10;
                table_detalle.AddCell(celld_l_2_1);

                PdfPCell celld_l_2_2 = new PdfPCell(new Phrase(detalles[0].REQ_COMPLETOS, font_texto_bold));
                celld_l_2_2.Border = PdfPCell.NO_BORDER;
                celld_l_2_2.CellEvent = new CustomBorder(solid, solid, solid, solid);
                celld_l_2_2.HorizontalAlignment = Element.ALIGN_CENTER;
                celld_l_2_2.VerticalAlignment = Element.ALIGN_CENTER;
                table_detalle.AddCell(celld_l_2_2);
               
                PdfPCell celld_l_3_1 = new PdfPCell(new Phrase("3.- CONSULTA EN RENIEC", font_texto_bold));
                celld_l_3_1.Border = PdfPCell.NO_BORDER;
                celld_l_3_1.CellEvent = new CustomBorder(solid, solid, solid, solid);
                celld_l_3_1.HorizontalAlignment = Element.ALIGN_LEFT;
                celld_l_3_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                celld_l_3_1.PaddingLeft = 10;
                table_detalle.AddCell(celld_l_3_1);

                PdfPCell celld_l_3_2 = new PdfPCell(new Phrase(detalles[0].CON_RENIEC, font_texto_bold));
                celld_l_3_2.Border = PdfPCell.NO_BORDER;
                celld_l_3_2.CellEvent = new CustomBorder(solid, solid, solid, solid);
                celld_l_3_2.HorizontalAlignment = Element.ALIGN_CENTER;
                celld_l_3_2.VerticalAlignment = Element.ALIGN_CENTER;
                table_detalle.AddCell(celld_l_3_2);

                
                PdfPCell celld_l_4_1 = new PdfPCell(new Phrase("4.- FECHA DE RESOL. NOMBRAMIENTO", font_texto_bold));
                celld_l_4_1.Border = PdfPCell.NO_BORDER;
                celld_l_4_1.CellEvent = new CustomBorder(solid, solid, solid, solid);
                celld_l_4_1.HorizontalAlignment = Element.ALIGN_LEFT;
                celld_l_4_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                celld_l_4_1.PaddingLeft = 10;
                table_detalle.AddCell(celld_l_4_1);

                PdfPCell celld_l_4_2 = new PdfPCell(new Phrase("", font_texto));
                celld_l_4_2.Border = PdfPCell.NO_BORDER;
                celld_l_4_2.CellEvent = new CustomBorder(solid, solid, solid, solid);
                celld_l_4_2.HorizontalAlignment = Element.ALIGN_CENTER;
                celld_l_4_2.VerticalAlignment = Element.ALIGN_CENTER;
                table_detalle.AddCell(celld_l_4_2);

                PdfPCell celld_l_5_1 = new PdfPCell(new Phrase("5.- FECHA DE RESOL. DE CESE", font_texto_bold));
                celld_l_5_1.Border = PdfPCell.NO_BORDER;
                celld_l_5_1.CellEvent = new CustomBorder(solid, solid, solid, solid);
                celld_l_5_1.HorizontalAlignment = Element.ALIGN_LEFT;
                celld_l_5_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                celld_l_5_1.PaddingLeft = 10;
                table_detalle.AddCell(celld_l_5_1);

                PdfPCell celld_l_5_2 = new PdfPCell(new Phrase("", font_texto));
                celld_l_5_2.Border = PdfPCell.NO_BORDER;
                celld_l_5_2.CellEvent = new CustomBorder(solid, solid, solid, solid);
                celld_l_5_2.HorizontalAlignment = Element.ALIGN_CENTER;
                celld_l_5_2.VerticalAlignment = Element.ALIGN_CENTER;
                table_detalle.AddCell(celld_l_5_2);

                PdfPCell celld_l_6_1 = new PdfPCell(new Phrase("6.- CAUSA DE CESE", font_texto_bold));
                celld_l_6_1.Border = PdfPCell.NO_BORDER;
                celld_l_6_1.CellEvent = new CustomBorder(solid, solid, solid, solid);
                celld_l_6_1.HorizontalAlignment = Element.ALIGN_LEFT;
                celld_l_6_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                celld_l_6_1.PaddingLeft = 10;
                table_detalle.AddCell(celld_l_6_1);

                PdfPCell celld_l_6_2 = new PdfPCell(new Phrase("", font_texto));
                celld_l_6_2.Border = PdfPCell.NO_BORDER;
                celld_l_6_2.CellEvent = new CustomBorder(solid, solid, solid, solid);
                celld_l_6_2.HorizontalAlignment = Element.ALIGN_CENTER;
                celld_l_6_2.VerticalAlignment = Element.ALIGN_CENTER;
                table_detalle.AddCell(celld_l_6_2);

                PdfPCell celld_l_7_1 = new PdfPCell(new Phrase("7.- ULTIMA APORTACION ", font_texto_bold));
                celld_l_7_1.Border = PdfPCell.NO_BORDER;
                celld_l_7_1.CellEvent = new CustomBorder(solid, solid, solid, solid);
                celld_l_7_1.HorizontalAlignment = Element.ALIGN_LEFT;
                celld_l_7_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                celld_l_7_1.PaddingLeft = 10;
                table_detalle.AddCell(celld_l_7_1);

                PdfPCell celld_l_7_2 = new PdfPCell(new Phrase("", font_texto));
                celld_l_7_2.Border = PdfPCell.NO_BORDER;
                celld_l_7_2.CellEvent = new CustomBorder(solid, solid, solid, solid);
                celld_l_7_2.HorizontalAlignment = Element.ALIGN_CENTER;
                celld_l_7_2.VerticalAlignment = Element.ALIGN_CENTER;
                table_detalle.AddCell(celld_l_7_2);

                PdfPCell celld_l_8_1 = new PdfPCell(new Phrase("8.- MODALIDAD DE PAGO", font_texto_bold));
                celld_l_8_1.Border = PdfPCell.NO_BORDER;
                celld_l_8_1.CellEvent = new CustomBorder(solid, solid, solid, solid);
                celld_l_8_1.HorizontalAlignment = Element.ALIGN_LEFT;
                celld_l_8_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                celld_l_8_1.PaddingLeft = 10;
                table_detalle.AddCell(celld_l_8_1);

                PdfPCell celld_l_8_2 = new PdfPCell(new Phrase("", font_texto));
                celld_l_8_2.Border = PdfPCell.NO_BORDER;
                celld_l_8_2.CellEvent = new CustomBorder(solid, solid, solid, solid);
                celld_l_8_2.HorizontalAlignment = Element.ALIGN_CENTER;
                celld_l_8_2.VerticalAlignment = Element.ALIGN_CENTER;
                table_detalle.AddCell(celld_l_8_2);

                PdfPCell celld_l_9_1 = new PdfPCell(new Phrase("9.- CREDITOS VIGENTES", font_texto_bold));
                celld_l_9_1.Border = PdfPCell.NO_BORDER;
                celld_l_9_1.CellEvent = new CustomBorder(solid, solid, solid, solid);
                celld_l_9_1.HorizontalAlignment = Element.ALIGN_LEFT;
                celld_l_9_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                celld_l_9_1.PaddingLeft = 10;
                table_detalle.AddCell(celld_l_9_1);

                PdfPCell celld_l_9_2 = new PdfPCell(new Phrase("", font_texto));
                celld_l_9_2.Border = PdfPCell.NO_BORDER;
                celld_l_9_2.CellEvent = new CustomBorder(solid, solid, solid, solid);
                celld_l_9_2.HorizontalAlignment = Element.ALIGN_CENTER;
                celld_l_9_2.VerticalAlignment = Element.ALIGN_CENTER;
                table_detalle.AddCell(celld_l_9_2);

                PdfPCell celld_l_10_1 = new PdfPCell(new Phrase("10.- OTRAS VERIFICACIONES", font_texto_bold));
                celld_l_10_1.Border = PdfPCell.NO_BORDER;
                celld_l_10_1.CellEvent = new CustomBorder(solid, solid, solid, solid);
                celld_l_10_1.HorizontalAlignment = Element.ALIGN_LEFT;
                celld_l_10_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                celld_l_10_1.PaddingLeft = 10;
                table_detalle.AddCell(celld_l_10_1);

                PdfPCell celld_l_10_2 = new PdfPCell(new Phrase("", font_texto));
                celld_l_10_2.Border = PdfPCell.NO_BORDER;
                celld_l_10_2.CellEvent = new CustomBorder(solid, solid, solid, solid);
                celld_l_10_2.HorizontalAlignment = Element.ALIGN_CENTER;
                celld_l_10_2.VerticalAlignment = Element.ALIGN_CENTER;
                table_detalle.AddCell(celld_l_10_2);

                document.Add(table_detalle);

                PdfPCell cellPrincipal = new PdfPCell();

                // Crear una tabla "interna"
                PdfPTable tablaInterna = new PdfPTable(table_detalle); // Una sola columna
                tablaInterna.AddCell(new Phrase("Contenido de la sub-celda"));

                // Agregar la tabla interna a la celda principal
                cellPrincipal.AddElement(tablaInterna);

                // Agregar la celda principal a la tabla principal
                table_detalle.AddCell(cellPrincipal);


                document.Close();

                if (flag)
                {
                    try
                    {
                        PdfReader.unethicalreading = true;
                        PdfReader reader = new PdfReader(arrayOutputStream_o.ToArray());
                        PdfStamper stamper = new PdfStamper(reader, arrayOutputStream_e);
                        stamper.SetEncryption(PdfWriter.STRENGTH128BITS, "XXX", null, PdfWriter.ALLOW_PRINTING);
                        stamper.Close();
                        reader.Close();
                        /*File file =new File(pdf_original); 
                        while(file.exists()){
                            file.delete();
                        }*/
                    }
                    catch (Exception ex)
                    {                       
                        log.Info(ex.Message);
                    }

                    return arrayOutputStream_e;
                }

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