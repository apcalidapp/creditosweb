using iTextSharp.text;
using iTextSharp.text.pdf;
using iTextSharp.text.pdf.draw;
using log4net.Repository.Hierarchy;
using System;
using System.Collections.Generic;
using System.IO;
using System.Web.UI.DataVisualization.Charting;
using System.Web.UI.WebControls;


namespace DocumentosDigitales.Models
{
    public class DocumentoAceptacionExpediente
    {
        readonly log4net.ILog log = log4net.LogManager.GetLogger(
          System.Reflection.MethodBase.GetCurrentMethod().DeclaringType

      );

        public MemoryStream CrearDocumentoAceptacionExpediente(List<AceptacionDetalle> detalles)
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
                HeaderHRPageEvent pageEvent = new HeaderHRPageEvent();
                writer.PageEvent = pageEvent;                
                document.Open();

                BaseColor color = new BaseColor(0, 53, 153);
                Font font_titulo = FontFactory.GetFont("Helvetica", 15F, Font.BOLD, color);
                Font font_texto_cab = FontFactory.GetFont("Helvetica", 11F, Font.NORMAL);
                Font font_texto_cab_bold = FontFactory.GetFont("Helvetica", 11F, Font.BOLD);
                Font font_texto = FontFactory.GetFont("Helvetica", 14F, Font.NORMAL);
                Font font_texto_bold = FontFactory.GetFont("Helvetica", 14F, Font.BOLD);


                Paragraph parrafo = new Paragraph("\n", font_titulo);
                parrafo.Alignment = Element.ALIGN_CENTER;
                document.Add(parrafo);
                
                parrafo = new Paragraph("PROCESO DE ACEPTACIÓN DE EXPEDIENTE", font_titulo);
                parrafo.Alignment = Element.ALIGN_CENTER;
                document.Add(parrafo);
                
                parrafo.SpacingAfter = 45;
                

                LineDash solid = new SolidLine();
                solid.setColor(0, 53, 153);

                float[] widths_laboral = { 0.35f, 0.65f };
                PdfPTable table_laboral = new PdfPTable(widths_laboral);
                table_laboral.WidthPercentage = 100;
                table_laboral.DefaultCell.UseAscender = true;
                table_laboral.DefaultCell.UseDescender = true;
                table_laboral.SpacingBefore = 10;
                table_laboral.SpacingAfter = 10;

                PdfPCell cell_l_1_1 = new PdfPCell(new Phrase("TIPO DE BENEFICIO", font_texto_cab_bold)); 
                cell_l_1_1.Border = PdfPCell.NO_BORDER;
                cell_l_1_1.CellEvent = new CustomBorder(null, null, null, null);
                cell_l_1_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_l_1_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_l_1_1.PaddingLeft = 10;
                table_laboral.AddCell(cell_l_1_1);

                
                PdfPCell cell_l_1_3 = new PdfPCell(new Phrase(": " + detalles[0].BENEFDES, font_texto_cab));
                cell_l_1_3.Border = PdfPCell.NO_BORDER;
                cell_l_1_3.CellEvent = new CustomBorder(null, null, null, null);
                cell_l_1_3.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_l_1_3.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_l_1_3.Colspan = 2;
                table_laboral.AddCell(cell_l_1_3);

                PdfPCell cell_l_2_1 = new PdfPCell(new Phrase("DOCENTE", font_texto_cab_bold));
                cell_l_2_1.Border = PdfPCell.NO_BORDER;
                cell_l_2_1.CellEvent = new CustomBorder(null, null, null, null);
                cell_l_2_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_l_2_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_l_2_1.PaddingLeft = 10;
                table_laboral.AddCell(cell_l_2_1);

                PdfPCell cell_l_2_3 = new PdfPCell(new Phrase(": " + detalles[0].ASOAPENOM, font_texto_cab));
                cell_l_2_3.Border = PdfPCell.NO_BORDER;
                cell_l_2_3.CellEvent = new CustomBorder(null, null, null, null);
                cell_l_2_3.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_l_2_3.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_l_2_3.Colspan = 5;
                table_laboral.AddCell(cell_l_2_3);

                PdfPCell cell_l_3_1 = new PdfPCell(new Phrase("DNI", font_texto_cab_bold));
                cell_l_3_1.Border = PdfPCell.NO_BORDER;
                cell_l_3_1.CellEvent = new CustomBorder(null, null, null, null);
                cell_l_3_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_l_3_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_l_3_1.PaddingLeft = 10;
                table_laboral.AddCell(cell_l_3_1);

                
                PdfPCell cell_l_3_3 = new PdfPCell(new Phrase(": " + detalles[0].ASODNI, font_texto_cab));
                cell_l_3_3.Border = PdfPCell.NO_BORDER;
                cell_l_3_3.CellEvent = new CustomBorder(null, null, null, null);
                cell_l_3_3.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_l_3_3.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_l_3_3.Colspan = 5;
                table_laboral.AddCell(cell_l_3_3);

                PdfPCell cell_l_4_1 = new PdfPCell(new Phrase("EXPEDIENTE VERIFICADO POR", font_texto_cab_bold));
                cell_l_4_1.Border = PdfPCell.NO_BORDER;
                cell_l_4_1.CellEvent = new CustomBorder(null, null, null, null);
                cell_l_4_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_l_4_1.VerticalAlignment = Element.ALIGN_TOP;
                cell_l_4_1.PaddingLeft = 10;
                table_laboral.AddCell(cell_l_4_1);

             

                PdfPCell cell_l_4_3 = new PdfPCell(new Phrase(": " + detalles[0].NOMBRE_VERI, font_texto_cab));
                cell_l_4_3.Border = PdfPCell.NO_BORDER;
                cell_l_4_3.CellEvent = new CustomBorder(null, null, null, null);
                cell_l_4_3.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_l_4_3.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_l_4_3.Colspan = 5;
                table_laboral.AddCell(cell_l_4_3);


                PdfPCell cell_l_5_1 = new PdfPCell(new Phrase("FECHA DE ACEPTACIÓN", font_texto_cab_bold));
                cell_l_5_1.Border = PdfPCell.NO_BORDER;
                cell_l_5_1.CellEvent = new CustomBorder(null, null, null, null);
                cell_l_5_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_l_5_1.VerticalAlignment = Element.ALIGN_TOP;
                cell_l_5_1.PaddingLeft = 10;
                table_laboral.AddCell(cell_l_5_1);

              
                PdfPCell cell_l_5_3 = new PdfPCell(new Phrase(": " + detalles[0].FEC_VERI_ACEPTA, font_texto_cab));
                cell_l_5_3.Border = PdfPCell.NO_BORDER;
                cell_l_5_3.CellEvent = new CustomBorder(null,null, null, null);
                cell_l_5_3.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_l_5_3.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_l_5_3.Colspan = 5;
                table_laboral.AddCell(cell_l_5_3);
                document.Add(table_laboral);

                LineSeparator ls = new LineSeparator(1f, 100f, BaseColor.BLACK, 1, 1); // Adjust thickness and width as needed
                document.Add(ls);

                //parrafo = new Paragraph("2. DATOS LABORALES", font_titulo);
                //parrafo.Alignment = Element.ALIGN_LEFT;
                //document.Add(parrafo);

                float[] widths_detalle = { 2.8f, 0.5f };
                PdfPTable table_detalle = new PdfPTable(widths_detalle);
                table_detalle.WidthPercentage = 80;
                table_detalle.DefaultCell.UseAscender = true;
                table_detalle.DefaultCell.UseDescender = true;

                table_detalle.SpacingBefore = 15;
                table_detalle.SpacingAfter = 10;

                PdfPCell celld_l_1_1 = new PdfPCell(new Phrase("1.- TIPO DE SOLICITUD Y FIRMA", font_texto_bold));
                celld_l_1_1.Border = PdfPCell.NO_BORDER;
                celld_l_1_1.CellEvent = new CustomBorder(solid, null, solid, solid);
                celld_l_1_1.HorizontalAlignment = Element.ALIGN_LEFT;
                celld_l_1_1.VerticalAlignment = Element.ALIGN_MIDDLE;                
                celld_l_1_1.PaddingLeft = 10;
                table_detalle.AddCell(celld_l_1_1);

                PdfPCell celld_l_1_2 = new PdfPCell(new Phrase(detalles[0].TIP_SOLI_FIRMA, font_texto));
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

                PdfPCell celld_l_4_2 = new PdfPCell(new Phrase(detalles[0].VER_FEC_RES_NOM, font_texto));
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

                PdfPCell celld_l_5_2 = new PdfPCell(new Phrase(detalles[0].VER_REC_RES_CES, font_texto));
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

                PdfPCell celld_l_6_2 = new PdfPCell(new Phrase(detalles[0].CAU_CESE, font_texto));
                celld_l_6_2.Border = PdfPCell.NO_BORDER;
                celld_l_6_2.CellEvent = new CustomBorder(solid, solid, solid, solid);
                celld_l_6_2.HorizontalAlignment = Element.ALIGN_CENTER;
                celld_l_6_2.VerticalAlignment = Element.ALIGN_CENTER;
                table_detalle.AddCell(celld_l_6_2);

                PdfPCell celld_l_7_1 = new PdfPCell(new Phrase("7.- ULTIMA APORTACIÓN ", font_texto_bold));
                celld_l_7_1.Border = PdfPCell.NO_BORDER;
                celld_l_7_1.CellEvent = new CustomBorder(solid, solid, solid, solid);
                celld_l_7_1.HorizontalAlignment = Element.ALIGN_LEFT;
                celld_l_7_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                celld_l_7_1.PaddingLeft = 10;
                table_detalle.AddCell(celld_l_7_1);

                PdfPCell celld_l_7_2 = new PdfPCell(new Phrase(detalles[0].ULT_APORTACION, font_texto));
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

                PdfPCell celld_l_8_2 = new PdfPCell(new Phrase(detalles[0].MOD_PAGO, font_texto));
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

                PdfPCell celld_l_9_2 = new PdfPCell(new Phrase(detalles[0].CRE_VIGENTES, font_texto));
                celld_l_9_2.Border = PdfPCell.NO_BORDER;
                celld_l_9_2.CellEvent = new CustomBorder(solid, solid, solid, solid);
                celld_l_9_2.HorizontalAlignment = Element.ALIGN_CENTER;
                celld_l_9_2.VerticalAlignment = Element.ALIGN_CENTER;
                table_detalle.AddCell(celld_l_9_2);

                PdfPCell celld_l_10_1 = new PdfPCell(new Phrase("10.- VALIDACIÓN DE DICTAMEN", font_texto_bold));
                celld_l_10_1.Border = PdfPCell.NO_BORDER;
                celld_l_10_1.CellEvent = new CustomBorder(solid, solid, solid, solid);
                celld_l_10_1.HorizontalAlignment = Element.ALIGN_LEFT;
                celld_l_10_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                celld_l_10_1.PaddingLeft = 10;
                table_detalle.AddCell(celld_l_10_1);

                PdfPCell celld_l_10_2 = new PdfPCell(new Phrase(detalles[0].VAL_DICTAMEN, font_texto));
                celld_l_10_2.Border = PdfPCell.NO_BORDER;
                celld_l_10_2.CellEvent = new CustomBorder(solid, solid, solid, solid);
                celld_l_10_2.HorizontalAlignment = Element.ALIGN_CENTER;
                celld_l_10_2.VerticalAlignment = Element.ALIGN_CENTER;
                table_detalle.AddCell(celld_l_10_2);

                PdfPCell celld_l_11_1 = new PdfPCell(new Phrase("11.- OTRAS VERIFICACIONES\n     " + detalles[0].OTR_VER_TEXTO, font_texto_bold));
                celld_l_11_1.Border = PdfPCell.NO_BORDER;
                celld_l_11_1.CellEvent = new CustomBorder(solid, solid, solid, solid);
                celld_l_11_1.HorizontalAlignment = Element.ALIGN_LEFT;
                celld_l_11_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                celld_l_11_1.PaddingLeft = 10;
                table_detalle.AddCell(celld_l_11_1);

                PdfPCell celld_l_11_2 = new PdfPCell(new Phrase(detalles[0].OTR_VERIFICACIONES, font_texto));
                celld_l_11_2.Border = PdfPCell.NO_BORDER;
                celld_l_11_2.CellEvent = new CustomBorder(solid, solid, solid, solid);
                celld_l_11_2.HorizontalAlignment = Element.ALIGN_CENTER;
                celld_l_11_2.VerticalAlignment = Element.ALIGN_CENTER;
                table_detalle.AddCell(celld_l_11_2);

                document.Add(table_detalle);

                document.Add(ls);

                Paragraph p = new Paragraph(new Phrase("Impreso por : " + detalles[0].USUNOM, font_texto));
                document.Add(p);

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