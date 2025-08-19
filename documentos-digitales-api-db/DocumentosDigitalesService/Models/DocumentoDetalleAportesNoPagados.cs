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
    public class DocumentoDetalleAportesNoPagados
    {
        readonly log4net.ILog log = log4net.LogManager.GetLogger(
          System.Reflection.MethodBase.GetCurrentMethod().DeclaringType

      );

        public MemoryStream crearDetalleAportesNoPagados(CuentaCabecera cabecera, List<CuentaNoDescuento> nodescuento, bool flag)
        {
            MemoryStream arrayOutputStream_o = new MemoryStream();
            MemoryStream arrayOutputStream_e = new MemoryStream();
            Document document = new Document(PageSize.A4);
            try
            {                
                document.SetMargins(40, 40, 110, 30);
                PdfWriter writer = PdfWriter.GetInstance(document, arrayOutputStream_o);
                HeaderNAPageEventV3 pageEvent = new HeaderNAPageEventV3(cabecera);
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

                ILineDash solid_ci = new SolidLine();
                solid_ci.setColor(0, 53, 153);
                solid_ci.setLineaWidth(0.7f);


                float[] widths_cip = { 3, 1, 1, 1 };
                PdfPTable table_cuenta_p = new PdfPTable(widths_cip);
                table_cuenta_p.WidthPercentage = 95;
                table_cuenta_p.DefaultCell.UseAscender = true;
                table_cuenta_p.DefaultCell.UseDescender = true;
                table_cuenta_p.SpacingBefore = 10;


                PdfPCell cell_cp_1_1 = new PdfPCell(new Phrase("PERIODO", font_texto_bold));
                cell_cp_1_1.Border = PdfPCell.NO_BORDER;
                cell_cp_1_1.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, solid_ci);
                cell_cp_1_1.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_cp_1_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_cuenta_p.AddCell(cell_cp_1_1);

                PdfPCell cell_cp_1_4 = new PdfPCell(new Phrase("TOTAL APORTE", font_texto_bold));
                cell_cp_1_4.Border = PdfPCell.NO_BORDER;
                cell_cp_1_4.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, solid_ci);
                cell_cp_1_4.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_cp_1_4.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_cuenta_p.AddCell(cell_cp_1_4);

                PdfPCell cell_cp_1_5 = new PdfPCell(new Phrase("TOTAL PAGADO", font_texto_bold));
                cell_cp_1_5.Border = PdfPCell.NO_BORDER;
                cell_cp_1_5.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, solid_ci);
                cell_cp_1_5.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_cp_1_5.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_cuenta_p.AddCell(cell_cp_1_5);

                PdfPCell cell_cp_1_6 = new PdfPCell(new Phrase("POR PAGAR", font_texto_bold));
                cell_cp_1_6.Border = PdfPCell.NO_BORDER;
                cell_cp_1_6.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, solid_ci);
                cell_cp_1_6.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_cp_1_6.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_cuenta_p.AddCell(cell_cp_1_6);

                decimal totalNoPagada = 0;
                int lineas = 59;

                for (int i = 0; i < nodescuento.Count; i++)
                {
                    CuentaNoDescuento detalleD = nodescuento[i];


                    if (detalleD.MONTO_APORTE != null && detalleD.MONTO_APORTADO != null && detalleD.MONTO_PENDIENTE != null)
                    {
                        PdfPCell cell = new PdfPCell(new Phrase(detalleD.APOANO + " " + detalleD.APOMES + "            " + detalleD.MES, font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        if (i == lineas || i == lineas * 2 || i == lineas * 3 || i == lineas * 4 || i == lineas * 5 || i == lineas * 6 || i == lineas * 7 || i == lineas * 8 || i == lineas * 9 || i == lineas * 10)
                            cell.CellEvent = new CustomBorder(solid_ci, solid_ci, null, solid_ci);

                        else
                            cell.CellEvent = new CustomBorder(solid_ci, solid_ci, null, null);
                        cell.HorizontalAlignment = Element.ALIGN_LEFT;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_cuenta_p.AddCell(cell);

                        cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", detalleD.MONTO_APORTE), font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        if (i == lineas || i == lineas * 2 || i == lineas * 3 || i == lineas * 4 || i == lineas * 5 || i == lineas * 6 || i == lineas * 7 || i == lineas * 8 || i == lineas * 9 || i == lineas * 10)
                            cell.CellEvent = new CustomBorder(solid_ci, solid_ci, null, solid_ci);

                        else
                            cell.CellEvent = new CustomBorder(solid_ci, solid_ci, null, null);
                        cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_cuenta_p.AddCell(cell);

                        cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", detalleD.MONTO_APORTADO), font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        if (i == lineas || i == lineas * 2 || i == lineas * 3 || i == lineas * 4 || i == lineas * 5 || i == lineas * 6 || i == lineas * 7 || i == lineas * 8 || i == lineas * 9 || i == lineas * 10)
                            cell.CellEvent = new CustomBorder(solid_ci, solid_ci, null, solid_ci);

                        else
                            cell.CellEvent = new CustomBorder(solid_ci, solid_ci, null, null);
                        cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_cuenta_p.AddCell(cell);

                        cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", detalleD.MONTO_PENDIENTE), font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        if (i == lineas || i == lineas * 2 || i == lineas * 3 || i == lineas * 4 || i == lineas * 5 || i == lineas * 6 || i == lineas * 7 || i == lineas * 8 || i == lineas * 9 || i == lineas * 10)                        
                            cell.CellEvent = new CustomBorder(solid_ci, solid_ci, null, solid_ci);
                      
                        else                        
                            cell.CellEvent = new CustomBorder(solid_ci, solid_ci, null, null);
                       
                        cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_cuenta_p.AddCell(cell);
                        totalNoPagada += Math.Round((Convert.ToDecimal(detalleD.MONTO_PENDIENTE)), 2);
                    }
                    

                    if (i == lineas || i == lineas * 2 || i == lineas * 3 || i == lineas * 4 || i == lineas * 5 || i == lineas * 6 || i == lineas * 7 || i == lineas * 8 || i == lineas * 9 || i == lineas * 10)
                    {
                        document.Add(table_cuenta_p);
                        document.NewPage();                       
                        table_cuenta_p = new PdfPTable(widths_cip);
                        table_cuenta_p.WidthPercentage = 95;
                        table_cuenta_p.DefaultCell.UseAscender = true;
                        table_cuenta_p.DefaultCell.UseDescender = true;
                        table_cuenta_p.SpacingBefore = 10;


                        cell_cp_1_1 = new PdfPCell(new Phrase("PERIODO", font_texto_bold));
                        cell_cp_1_1.Border = PdfPCell.NO_BORDER;
                        cell_cp_1_1.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, solid_ci);
                        cell_cp_1_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_cp_1_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_cuenta_p.AddCell(cell_cp_1_1);

                         cell_cp_1_4 = new PdfPCell(new Phrase("TOTAL APORTE", font_texto_bold));
                        cell_cp_1_4.Border = PdfPCell.NO_BORDER;
                        cell_cp_1_4.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, solid_ci);
                        cell_cp_1_4.HorizontalAlignment = Element.ALIGN_RIGHT;
                        cell_cp_1_4.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_cuenta_p.AddCell(cell_cp_1_4);

                        cell_cp_1_1 = new PdfPCell(new Phrase("TOTAL PAGADO", font_texto_bold));
                        cell_cp_1_5.Border = PdfPCell.NO_BORDER;
                        cell_cp_1_5.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, solid_ci);
                        cell_cp_1_5.HorizontalAlignment = Element.ALIGN_RIGHT;
                        cell_cp_1_5.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_cuenta_p.AddCell(cell_cp_1_5);

                        cell_cp_1_1 = new PdfPCell(new Phrase("POR PAGAR", font_texto_bold));
                        cell_cp_1_6.Border = PdfPCell.NO_BORDER;
                        cell_cp_1_6.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, solid_ci);
                        cell_cp_1_6.HorizontalAlignment = Element.ALIGN_RIGHT;
                        cell_cp_1_6.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_cuenta_p.AddCell(cell_cp_1_6);
                    }
                    
                }

                PdfPCell cell_cp_3_1 = new PdfPCell(new Phrase("", font_texto));
                cell_cp_3_1.Border = PdfPCell.NO_BORDER;
                cell_cp_3_1.CellEvent = new CustomBorder(null, null, solid_ci, null);
                cell_cp_3_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_cp_3_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_cuenta_p.AddCell(cell_cp_3_1);

                PdfPCell cell_cp_3_4 = new PdfPCell(new Phrase("Total por pagar S/", font_texto_bold));
                cell_cp_3_4.Border = PdfPCell.NO_BORDER;
                cell_cp_3_4.CellEvent = new CustomBorder(solid_ci, null, solid_ci, solid_ci);
                cell_cp_3_4.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_cp_3_4.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_cp_3_4.Colspan = 2;
                table_cuenta_p.AddCell(cell_cp_3_4);


                PdfPCell cell_cp_3_6 = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", totalNoPagada), font_texto_bold));
                cell_cp_3_6.Border = PdfPCell.NO_BORDER;
                cell_cp_3_6.CellEvent = new CustomBorder(null, solid_ci, solid_ci, solid_ci);
                cell_cp_3_6.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_cp_3_6.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_cuenta_p.AddCell(cell_cp_3_6);

                document.Add(table_cuenta_p);

                document.Close();

                if (flag)
                {
                    try
                    {
                        PdfReader.unethicalreading = true;
                        PdfReader reader = new PdfReader(arrayOutputStream_o.ToArray());
                        PdfStamper stamper = new PdfStamper(reader, arrayOutputStream_e);
                        stamper.SetEncryption(PdfWriter.STRENGTH128BITS, cabecera.ASODNI, null, PdfWriter.ALLOW_PRINTING);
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