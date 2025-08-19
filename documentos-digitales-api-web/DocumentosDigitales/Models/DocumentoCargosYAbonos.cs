using iTextSharp.text;
using iTextSharp.text.pdf;
using iTextSharp.text.pdf.draw;
using iTextSharp.text.pdf.parser;
using log4net.Repository.Hierarchy;
using Org.BouncyCastle.Ocsp;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web.UI.DataVisualization.Charting;
using System.Web.UI.WebControls;


namespace DocumentosDigitales.Models
{
    public class DocumentoCargosYAbonos
    {
        readonly log4net.ILog log = log4net.LogManager.GetLogger(
          System.Reflection.MethodBase.GetCurrentMethod().DeclaringType

      );

        public MemoryStream crearReporteCargosYAbonos(PreCabecera cabecera, List<PreCreditos> creditos, List<PreFonSol> fonsolidarios, List<PreNivApo> nivAportes, List<PreDevApo> devAportes, List<PreCCI> cciS)
        {
            MemoryStream arrayOutputStream_o = new MemoryStream();
            MemoryStream arrayOutputStream_e = new MemoryStream();
            Document document = new Document(PageSize.A4);
            try
            {                
                document.SetMargins(40, 40, 30, 30);
                PdfWriter writer = PdfWriter.GetInstance(document, arrayOutputStream_o);
                HeaderNAPageEventV6 pageEvent = new HeaderNAPageEventV6(cabecera);
                writer.PageEvent = pageEvent;                
                document.Open();

                BaseColor color = new BaseColor(0, 53, 153);
                Font font_titulo = FontFactory.GetFont("Helvetica", 11F, Font.BOLD, color);
                Font font_subtitulo_color = FontFactory.GetFont("Helvetica", 10F, Font.BOLD, color);
                Font font_subtitulo = FontFactory.GetFont("Helvetica", 10F, Font.BOLD);
                Font font_texto = FontFactory.GetFont("Helvetica", 7F, Font.NORMAL);
                Font font_texto_informacion = FontFactory.GetFont("Helvetica", 7F, Font.ITALIC);
                Font font_texto_min = FontFactory.GetFont("Helvetica", 5F, Font.NORMAL);
                Font font_texto_blanco = FontFactory.GetFont("Helvetica", 8F, Font.NORMAL, BaseColor.WHITE);
                Font font_texto_bold = FontFactory.GetFont("Helvetica", 7F, Font.BOLD);

                LineDash solid_ci = new SolidLine();
                //solid_ci.setColor(0, 53, 153);
                solid_ci.setColor(0, 0, 0);
                solid_ci.setLineaWidth(0.7f);

                // Coordenadas de la línea (ajusta según sea necesario)
                float x1 = 50f;
                float y1 = 200f;
                float x2 = 250f;
                float y2 = 200f;



                float[] widths_cab = { 0.5f, 0.05f, 0.3f, 2 };
                PdfPTable table_cab = new PdfPTable(widths_cab);
                table_cab.WidthPercentage = 100;
                table_cab.DefaultCell.UseAscender = true;
                table_cab.DefaultCell.UseDescender = true;
                table_cab.SpacingAfter = 10;


                PdfPCell cell = new PdfPCell(new Phrase("LIQUIDACIÓN N°", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_cab.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_cab.AddCell(cell);

                cell = new PdfPCell(new Phrase(cabecera.PVSLBENNR, font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_cab.AddCell(cell);

                cell = new PdfPCell(new Phrase(cabecera.BENEFDES, font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_cab.AddCell(cell);


                cell = new PdfPCell(new Phrase("FECHA", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_cab.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_cab.AddCell(cell);

                cell = new PdfPCell(new Phrase(cabecera.PVSLFECBE, font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.Colspan = 2;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_cab.AddCell(cell);


                cell = new PdfPCell(new Phrase("ASOCIADO", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_cab.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_cab.AddCell(cell);

                cell = new PdfPCell(new Phrase(cabecera.ASOAPENOMDNI, font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.Colspan = 2;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_cab.AddCell(cell);

                document.Add(table_cab);

                LineSeparator ls = new LineSeparator(1f, 100f, BaseColor.BLACK, 1, 1); // Adjust thickness and width as needed
                document.Add(ls);

                if (creditos != null && creditos.Count > 0)
                {
                    Paragraph parrafo = new Paragraph(new Phrase("CUOTAS DE CRÉDITOS PAGADAS POR BENEFICIO", font_titulo));
                    parrafo.Alignment = Element.ALIGN_JUSTIFIED;
                    parrafo.SpacingBefore = 5;
                    document.Add(parrafo);


                    float[] widths_creditos = { 1, 0.3f, 0.5f, 0.5f, 0.4f, 0.4f, 0.4f, 0.4f, 0.4f, 0.5f };
                    PdfPTable table_creditos = new PdfPTable(widths_creditos);
                    table_creditos.WidthPercentage = 100;
                    table_creditos.DefaultCell.UseAscender = true;
                    table_creditos.DefaultCell.UseDescender = true;
                    table_creditos.SpacingBefore = 10;


                    cell = new PdfPCell(new Phrase("Crédito N°", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.Rowspan = 3;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_creditos.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Cuota", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.Rowspan = 3;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_creditos.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Fecha de", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_creditos.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Amortización", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.Rowspan = 3;
                    cell.CellEvent = new CustomBorder(null, null, solid_ci, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_creditos.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Interés", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_creditos.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Interés", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.Colspan = 2;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_creditos.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Fondo", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_creditos.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Gastos", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.Rowspan = 3;
                    cell.CellEvent = new CustomBorder(solid_ci, null, solid_ci, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_creditos.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Monto", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_creditos.AddCell(cell);


                    
                    cell = new PdfPCell(new Phrase("Vencimiento", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.Rowspan = 2;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, null, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_creditos.AddCell(cell);
                 
                    cell = new PdfPCell(new Phrase("(a) + (b)", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.Rowspan = 2;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, null, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_creditos.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Compen.", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;                    
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, null, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_creditos.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Proceso", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, null, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_creditos.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Desgrav.", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.Rowspan = 2;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, null, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_creditos.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Cobrado", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.Rowspan = 2;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, null, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_creditos.AddCell(cell);



                    cell = new PdfPCell(new Phrase("(a)", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, null, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_creditos.AddCell(cell);

                    cell = new PdfPCell(new Phrase("(b)", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, null, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_creditos.AddCell(cell);

                   // document.Add(table_creditos);



                    decimal totalAmortizacion = 0;
                    decimal totalInteres = 0;
                    decimal totalComp = 0;
                    decimal totalProceso = 0;
                    decimal totalFondo = 0;
                    decimal totalGastos = 0;
                    decimal totalMonto = 0;
                    decimal subtotalAmortizacion = 0;
                    decimal subtotalInteres = 0;
                    decimal subtotalComp = 0;
                    decimal subtotalProceso = 0;
                    decimal subtotalFondo = 0;
                    decimal subtotalGastos = 0;
                    decimal subtotalMonto = 0;

                    var groupedCreditos = creditos.GroupBy(credito => credito.CREDID)
                                      .Select(group => new
                                      {
                                          CREDID = group.Key, //This is the unique CREDID for the group
                                          Creditos = group.ToList() //This contains all PreCreditos with that CREDID
                                      });

                    foreach (var group in groupedCreditos)
                    {
                        subtotalAmortizacion = 0;
                        subtotalInteres = 0;
                        subtotalComp = 0;
                        subtotalProceso = 0;
                        subtotalFondo = 0;
                        subtotalGastos = 0;
                        subtotalMonto = 0;
                        
                        cell = new PdfPCell(new Phrase(group.CREDID, font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.Colspan = 10;
                        cell.CellEvent = new CustomBorder(null, null, null, null);
                        cell.HorizontalAlignment = Element.ALIGN_LEFT;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_creditos.AddCell(cell);


                        // Accessing individual PreCreditos within the group:
                        foreach (PreCreditos reg in group.Creditos)
                        {
                            cell = new PdfPCell(new Phrase("", font_texto));
                            cell.Border = PdfPCell.NO_BORDER;
                            cell.CellEvent = new CustomBorder(null, null, null, null);
                            cell.HorizontalAlignment = Element.ALIGN_CENTER;
                            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                            table_creditos.AddCell(cell);

                            cell = new PdfPCell(new Phrase(string.Format("{0:#,##0}", reg.CRECUOTA).ToString(), font_texto));
                            cell.Border = PdfPCell.NO_BORDER;
                            cell.CellEvent = new CustomBorder(null, null, null, null);
                            cell.HorizontalAlignment = Element.ALIGN_CENTER;
                            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                            table_creditos.AddCell(cell);

                            cell = new PdfPCell(new Phrase(reg.CREFVEN, font_texto));
                            cell.Border = PdfPCell.NO_BORDER;
                            cell.CellEvent = new CustomBorder(null, null, null, null);
                            cell.HorizontalAlignment = Element.ALIGN_CENTER;
                            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                            table_creditos.AddCell(cell);

                            cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", reg.CREAMORT), font_texto));
                            cell.Border = PdfPCell.NO_BORDER;
                            cell.CellEvent = new CustomBorder(null, null, null, null);
                            cell.HorizontalAlignment = Element.ALIGN_CENTER;
                            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                            table_creditos.AddCell(cell);

                            cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", reg.CREINTERES), font_texto));
                            cell.Border = PdfPCell.NO_BORDER;
                            cell.CellEvent = new CustomBorder(null, null, null, null);
                            cell.HorizontalAlignment = Element.ALIGN_CENTER;
                            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                            table_creditos.AddCell(cell);

                            cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", reg.INT_COMP), font_texto));
                            cell.Border = PdfPCell.NO_BORDER;
                            cell.CellEvent = new CustomBorder(null, null, null, null);
                            cell.HorizontalAlignment = Element.ALIGN_CENTER;
                            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                            table_creditos.AddCell(cell);

                            cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", reg.INT_FIN_PAG_IP), font_texto));
                            cell.Border = PdfPCell.NO_BORDER;
                            cell.CellEvent = new CustomBorder(null, null, null, null);
                            cell.HorizontalAlignment = Element.ALIGN_CENTER;
                            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                            table_creditos.AddCell(cell);

                            cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", reg.MONCOBDESGRAV), font_texto));
                            cell.Border = PdfPCell.NO_BORDER;
                            cell.CellEvent = new CustomBorder(null, null, null, null);
                            cell.HorizontalAlignment = Element.ALIGN_CENTER;
                            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                            table_creditos.AddCell(cell);

                            cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", reg.CREFLAT), font_texto));
                            cell.Border = PdfPCell.NO_BORDER;
                            cell.CellEvent = new CustomBorder(null, null, null, null);
                            cell.HorizontalAlignment = Element.ALIGN_CENTER;
                            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                            table_creditos.AddCell(cell);

                            cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", reg.CREMTOCOB), font_texto));
                            cell.Border = PdfPCell.NO_BORDER;
                            cell.CellEvent = new CustomBorder(null, null, null, null);
                            cell.HorizontalAlignment = Element.ALIGN_CENTER;
                            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                            table_creditos.AddCell(cell);


                            subtotalAmortizacion += reg.CREAMORT;
                            subtotalInteres += reg.CREINTERES;
                            subtotalComp += reg.INT_COMP;
                            subtotalProceso += reg.INT_FIN_PAG_IP;
                            subtotalFondo += reg.MONCOBDESGRAV;
                            subtotalGastos += reg.CREFLAT;
                            subtotalMonto += reg.CREMTOCOB;


                            totalAmortizacion += reg.CREAMORT;
                            totalInteres += reg.CREINTERES;
                            totalComp += reg.INT_COMP;
                            totalProceso += reg.INT_FIN_PAG_IP;
                            totalFondo += reg.MONCOBDESGRAV;
                            totalGastos += reg.CREFLAT;
                            totalMonto += reg.CREMTOCOB;
                        }

                        //subTotal
                        cell = new PdfPCell(new Phrase("", font_texto));
                        cell.Border = PdfPCell.NO_BORDER;                       
                        cell.CellEvent = new CustomBorder(null, null, solid_ci, solid_ci);
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_creditos.AddCell(cell);

                        cell = new PdfPCell(new Phrase("TOTAL CRÉDITO:", font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.Colspan = 2;
                        cell.CellEvent = new CustomBorder(null, null, solid_ci, solid_ci);
                        cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_creditos.AddCell(cell);

                        cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", subtotalAmortizacion), font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(null, null, solid_ci, solid_ci);
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_creditos.AddCell(cell);

                        cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", subtotalInteres), font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(null, null, solid_ci, solid_ci);
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_creditos.AddCell(cell);

                        cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", subtotalComp), font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(null, null, solid_ci, solid_ci);
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_creditos.AddCell(cell);

                        cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", subtotalProceso), font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(null, null, solid_ci, solid_ci);
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_creditos.AddCell(cell);

                        cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", subtotalFondo), font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(null, null, solid_ci, solid_ci);
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_creditos.AddCell(cell);

                        cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", subtotalGastos), font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(null, null, solid_ci, solid_ci);
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_creditos.AddCell(cell);

                        cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", subtotalMonto), font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(null, null, solid_ci, solid_ci);
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_creditos.AddCell(cell);

                    }

                    //Total
                    cell = new PdfPCell(new Phrase("", font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, null, solid_ci, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_creditos.AddCell(cell);

                    cell = new PdfPCell(new Phrase("TOTAL:", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.Colspan = 2;
                    cell.CellEvent = new CustomBorder(null, null, solid_ci, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_creditos.AddCell(cell);

                    cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", totalAmortizacion), font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, null, solid_ci, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_creditos.AddCell(cell);

                    cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", totalInteres), font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, null, solid_ci, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_creditos.AddCell(cell);

                    cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", totalComp), font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, null, solid_ci, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_creditos.AddCell(cell);

                    cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", totalProceso), font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, null, solid_ci, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_creditos.AddCell(cell);

                    cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", totalFondo), font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, null, solid_ci, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_creditos.AddCell(cell);

                    cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", totalGastos), font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, null, solid_ci, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_creditos.AddCell(cell);

                    cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", totalMonto), font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, null, solid_ci, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_creditos.AddCell(cell);

                    document.Add(table_creditos);

                    parrafo = new Paragraph(new Phrase("- (D):CUOTAS DIFERIDAS, AL SER PAGADAS SE APLICARÁ LOS INTERESES REPECTIVOS.", font_subtitulo));
                    parrafo.Alignment = Element.ALIGN_JUSTIFIED;
                    parrafo.SpacingAfter = 20;
                    document.Add(parrafo);


                    ls = new LineSeparator(1f, 100f, BaseColor.BLACK, 1, 1); // Adjust thickness and width as needed
                    document.Add(ls);
                }

                if (fonsolidarios != null && fonsolidarios.Count > 0)
                {
                    Paragraph parrafo = new Paragraph(new Phrase("MONTO DEVUELTO AL FONDO SOLIDARIO", font_titulo));
                    parrafo.Alignment = Element.ALIGN_JUSTIFIED;
                    parrafo.SpacingAfter = 5;
                    document.Add(parrafo);


                    float[] widths_fonsol = { 1, 1, 1, 2, 0.5f };
                    PdfPTable table_fonsol = new PdfPTable(widths_fonsol);
                    table_fonsol.WidthPercentage = 100;
                    table_fonsol.DefaultCell.UseAscender = true;
                    table_fonsol.DefaultCell.UseDescender = true;
                    table_fonsol.SpacingBefore = 10;
                    table_fonsol.SpacingAfter = 20;


                    cell = new PdfPCell(new Phrase("Número de", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_fonsol.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Importe devuelto", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_fonsol.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Usuario que realizo", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, null, solid_ci, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_fonsol.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Estado de la deuda", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.Rowspan = 2;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_fonsol.AddCell(cell);

                    cell = new PdfPCell(new Phrase(" ", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_fonsol.AddCell(cell);


                    cell = new PdfPCell(new Phrase("deuda", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, null, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_fonsol.AddCell(cell);

                    cell = new PdfPCell(new Phrase("al fondo", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, null, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_fonsol.AddCell(cell);

                    cell = new PdfPCell(new Phrase("la devolución", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, null, null, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_fonsol.AddCell(cell);

                    cell = new PdfPCell(new Phrase(" ", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_fonsol.AddCell(cell);


                    decimal total = 0;

                    foreach (PreFonSol reg in fonsolidarios)
                    {
                        cell = new PdfPCell(new Phrase(reg.NUM_DEU, font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(null, null, null, null);
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_fonsol.AddCell(cell);

                        cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", reg.IMP_COB_DEU), font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(null, null, null, null);
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_fonsol.AddCell(cell);

                        cell = new PdfPCell(new Phrase(reg.USU_COB_DEU, font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(null, null, null, null);
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_fonsol.AddCell(cell);

                        cell = new PdfPCell(new Phrase(reg.EST_COB_COD + " " + reg.EST_COB_DES, font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(null, null, null, null);
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_fonsol.AddCell(cell);

                        cell = new PdfPCell(new Phrase(" ", font_texto_bold));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(null, null, null, null);
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_fonsol.AddCell(cell);

                        total += reg.IMP_COB_DEU;

                    }

                    //Total                    
                    cell = new PdfPCell(new Phrase("Total:", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, null, solid_ci, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_fonsol.AddCell(cell);

                    cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", total), font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, null, solid_ci, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_fonsol.AddCell(cell);

                    cell = new PdfPCell(new Phrase("", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.Colspan = 3;
                    cell.CellEvent = new CustomBorder(null, null, solid_ci, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_fonsol.AddCell(cell);


                    document.Add(table_fonsol);

                    ls = new LineSeparator(1f, 100f, BaseColor.BLACK, 1, 1); // Adjust thickness and width as needed
                    document.Add(ls);
                }



                if (nivAportes != null && nivAportes.Count > 0)
                {
                    Paragraph parrafo = new Paragraph(new Phrase("NIVELACIONES DE APORTES EFECTUADA POR BENEFICIOS", font_titulo));
                    parrafo.Alignment = Element.ALIGN_JUSTIFIED;
                    parrafo.SpacingAfter = 20;
                    document.Add(parrafo);


                    float[] widths_nivapo = { 1, 1, 1, 2 };
                    PdfPTable table_nivapo = new PdfPTable(widths_nivapo);
                    table_nivapo.WidthPercentage = 100;
                    table_nivapo.DefaultCell.UseAscender = true;
                    table_nivapo.DefaultCell.UseDescender = true;
                    table_nivapo.SpacingBefore = 10;
                    table_nivapo.SpacingAfter = 20;


                    cell = new PdfPCell(new Phrase("Año al que", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_nivapo.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Mes al que", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_nivapo.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Monto", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_nivapo.AddCell(cell);

                    cell = new PdfPCell(new Phrase(" ", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, null, null, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_nivapo.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Corresponde", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, null, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_nivapo.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Corresponde", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, null, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_nivapo.AddCell(cell);

                    cell = new PdfPCell(new Phrase("registrado", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, null, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_nivapo.AddCell(cell);

                    cell = new PdfPCell(new Phrase(" ", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, null, null, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_nivapo.AddCell(cell);

                    cell = new PdfPCell(new Phrase("el aporte", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, null, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_nivapo.AddCell(cell);

                    cell = new PdfPCell(new Phrase("el aporte", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, null, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_nivapo.AddCell(cell);

                    cell = new PdfPCell(new Phrase("del aporte", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, null, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_nivapo.AddCell(cell);

                    cell = new PdfPCell(new Phrase(" ", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, null, null, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_nivapo.AddCell(cell);

                    decimal total = 0;

                    foreach (PreNivApo reg in nivAportes)
                    {
                        cell = new PdfPCell(new Phrase(reg.TRANSANO, font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(null, null, null, null);
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_nivapo.AddCell(cell);

                        cell = new PdfPCell(new Phrase(reg.MESDESL, font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(null, null, null, null);
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_nivapo.AddCell(cell);

                        cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", reg.TRANSMTO), font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(null, null, null, null);
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_nivapo.AddCell(cell);

                        cell = new PdfPCell(new Phrase(" ", font_texto_bold));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(null, null, null, null);
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_nivapo.AddCell(cell);

                        total += reg.TRANSMTO;

                    }

                    //Total
                    cell = new PdfPCell(new Phrase("", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, null, solid_ci, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_nivapo.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Total:", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, null, solid_ci, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_nivapo.AddCell(cell);

                    cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", total), font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, null, solid_ci, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_nivapo.AddCell(cell);

                    cell = new PdfPCell(new Phrase("", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_nivapo.AddCell(cell);


                    document.Add(table_nivapo);

                    ls = new LineSeparator(1f, 100f, BaseColor.BLACK, 1, 1); // Adjust thickness and width as needed
                    document.Add(ls);
                }


                if (devAportes != null && devAportes.Count > 0)
                {
                    Paragraph parrafo = new Paragraph(new Phrase("DEVOLUCIONES DE APORTES EFECTUADA POR BENEFICIOS", font_titulo));
                    parrafo.Alignment = Element.ALIGN_JUSTIFIED;
                    parrafo.SpacingAfter = 5;
                    document.Add(parrafo);


                    float[] widths_devapo = { 1, 1, 1, 2 };
                    PdfPTable table_devapo = new PdfPTable(widths_devapo);
                    table_devapo.WidthPercentage = 100;
                    table_devapo.DefaultCell.UseAscender = true;
                    table_devapo.DefaultCell.UseDescender = true;
                    table_devapo.SpacingBefore = 10;


                    cell = new PdfPCell(new Phrase("Año al que", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_devapo.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Mes al que", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_devapo.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Monto", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_devapo.AddCell(cell);

                    cell = new PdfPCell(new Phrase(" ", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, null, null, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_devapo.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Corresponde", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, null, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_devapo.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Corresponde", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, null, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_devapo.AddCell(cell);

                    cell = new PdfPCell(new Phrase("registrado", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, null, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_devapo.AddCell(cell);

                    cell = new PdfPCell(new Phrase(" ", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, null, null, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_devapo.AddCell(cell);

                    cell = new PdfPCell(new Phrase("el aporte", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, null, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_devapo.AddCell(cell);

                    cell = new PdfPCell(new Phrase("el aporte", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, null, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_devapo.AddCell(cell);

                    cell = new PdfPCell(new Phrase("del aporte", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, null, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_devapo.AddCell(cell);

                    cell = new PdfPCell(new Phrase(" ", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, null, null, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_devapo.AddCell(cell);

                    decimal total = 0;

                    foreach (PreDevApo reg in devAportes)
                    {
                        cell = new PdfPCell(new Phrase(reg.APOANO, font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(null, null, null, null);
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_devapo.AddCell(cell);

                        cell = new PdfPCell(new Phrase(reg.MESDESL, font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(null, null, null, null);
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_devapo.AddCell(cell);

                        cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", reg.DEVMTO), font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(null, null, null, null);
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_devapo.AddCell(cell);

                        cell = new PdfPCell(new Phrase(" ", font_texto_bold));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(null, null, null, null);
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_devapo.AddCell(cell);

                        total += reg.DEVMTO;

                    }

                    //Total
                    cell = new PdfPCell(new Phrase("", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, null, solid_ci, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_devapo.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Total:", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, null, solid_ci, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_devapo.AddCell(cell);

                    cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", total), font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, null, solid_ci, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_devapo.AddCell(cell);

                    cell = new PdfPCell(new Phrase("", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_devapo.AddCell(cell);


                    document.Add(table_devapo);

                    ls = new LineSeparator(1f, 100f, BaseColor.BLACK, 1, 1); // Adjust thickness and width as needed
                    document.Add(ls);
                }


                if (cciS != null && cciS.Count > 0)
                {
                    Paragraph parrafo = new Paragraph(new Phrase("APLICACIONES CON CARGO A CUENTA INDIVIDUAL", font_titulo));
                    parrafo.Alignment = Element.ALIGN_JUSTIFIED;
                    parrafo.SpacingAfter = 5;
                    document.Add(parrafo);


                    float[] widths_cci = { 1, 1, 1, 2, 0.5f };
                    PdfPTable table_cci = new PdfPTable(widths_cci);
                    table_cci.WidthPercentage = 100;
                    table_cci.DefaultCell.UseAscender = true;
                    table_cci.DefaultCell.UseDescender = true;
                    table_cci.SpacingBefore = 10;
                    table_cci.SpacingAfter = 20;


                    cell = new PdfPCell(new Phrase("Número de", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_cci.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Fecha de", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_cci.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Número de", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, null, solid_ci, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_cci.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Monto", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;                    
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_cci.AddCell(cell);

                    cell = new PdfPCell(new Phrase(" ", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_cci.AddCell(cell);


                    cell = new PdfPCell(new Phrase("CCI", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, null, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_cci.AddCell(cell);

                    cell = new PdfPCell(new Phrase("CCI", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, null, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_cci.AddCell(cell);

                    cell = new PdfPCell(new Phrase("crédito", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, null, null, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_cci.AddCell(cell);

                    cell = new PdfPCell(new Phrase("cobrado", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid_ci, solid_ci, null, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_cci.AddCell(cell);

                    cell = new PdfPCell(new Phrase(" ", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_cci.AddCell(cell);


                    decimal total = 0;

                    foreach (PreCCI reg in cciS)
                    {
                        cell = new PdfPCell(new Phrase(reg.CODAPLICA, font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(null, null, null, null);
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_cci.AddCell(cell);

                        cell = new PdfPCell(new Phrase(reg.FECOPERA, font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(null, null, null, null);
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_cci.AddCell(cell);

                        cell = new PdfPCell(new Phrase(reg.CREDID, font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(null, null, null, null);
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_cci.AddCell(cell);

                        cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", reg.MONAPL), font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(null, null, null, null);
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_cci.AddCell(cell);

                        cell = new PdfPCell(new Phrase(" ", font_texto_bold));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(null, null, null, null);
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_cci.AddCell(cell);

                        total += reg.MONAPL;

                    }

                    //Total
                    cell = new PdfPCell(new Phrase(" ", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.Colspan = 2;
                    cell.CellEvent = new CustomBorder(null, null, solid_ci, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_cci.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Total:", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, null, solid_ci, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_cci.AddCell(cell);

                    cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", total), font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, null, solid_ci, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_cci.AddCell(cell);

                    cell = new PdfPCell(new Phrase(" ", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;                    
                    cell.CellEvent = new CustomBorder(null, null, solid_ci, solid_ci);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    table_cci.AddCell(cell);


                    document.Add(table_cci);

                    ls = new LineSeparator(1f, 100f, BaseColor.BLACK, 1, 1); // Adjust thickness and width as needed
                    document.Add(ls);
                }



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