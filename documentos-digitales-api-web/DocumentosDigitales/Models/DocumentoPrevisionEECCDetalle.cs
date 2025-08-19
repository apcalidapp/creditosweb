using iTextSharp.text;
using iTextSharp.text.pdf;
using iTextSharp.tool.xml.html.table;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;

namespace DocumentosDigitales.Models
{
    public class DocumentoPrevisionEECCDetalle
    {
        public MemoryStream crearEECCDetalle_Pdf(PrevisionEECCEntity entity, List<PrevisionEECCEntityDetalle> ListDet, bool encrypt)
        {
            MemoryStream arrayOutputStream_o = new MemoryStream();
            MemoryStream arrayOutputStream_e = new MemoryStream();
            Document document = new Document(PageSize.A4);
            try
            {

                LineDash solid = new SolidLine();
                solid.setLineaWidth(0.5f);
                RoundRectangle rr = new RoundRectangle();
                document.SetMargins(40, 40, 20, 20);
                PdfWriter writer = PdfWriter.GetInstance(document, arrayOutputStream_o);
                PageEventHelper pageEvent = new PageEventHelper(entity);
                writer.PageEvent = pageEvent;
                document.Open();
                
                int R = 11;
                int G = 121;
                int B = 197;


                Font font_titulo = FontFactory.GetFont(BaseFont.HELVETICA, 9F, Font.BOLD);
                Font font_texto = FontFactory.GetFont(BaseFont.HELVETICA, 11F, Font.NORMAL);
                Font font_texto_bold = FontFactory.GetFont(BaseFont.HELVETICA, 11F, Font.BOLD);
                Font font_texto_bold_9 = FontFactory.GetFont(BaseFont.HELVETICA, 9F, Font.BOLD);
                Font font_texto_9 = FontFactory.GetFont(BaseFont.HELVETICA, 9F, Font.NORMAL);
                Font font_texto_bold_8 = FontFactory.GetFont(BaseFont.HELVETICA, 8, Font.BOLD);
                Font font_texto_8 = FontFactory.GetFont(BaseFont.HELVETICA, 8F, Font.NORMAL);
                Font font_texto_7 = FontFactory.GetFont(BaseFont.HELVETICA, 7F, Font.NORMAL);
                Font font_texto_7_bold = FontFactory.GetFont(BaseFont.HELVETICA, 7F, Font.BOLD);
                Font font_texto_9_white = FontFactory.GetFont(BaseFont.HELVETICA, 9F, Font.NORMAL);
                Font font_texto_10 = FontFactory.GetFont(BaseFont.HELVETICA, 10F, Font.NORMAL);
                Font font_small_bold = FontFactory.GetFont(BaseFont.HELVETICA, 5, Font.BOLD);
               

                string texto = "";
                string texto2 = "";
                string texto3= "";
                string texto4 = "";
                                
                
                //filas
                decimal? interes=0;
                decimal? bonus=0;
                decimal? aporte=0;
                decimal? dev_aporte=0;
                PdfPCell cell = null;

                //detalle
                float[] columnWidthsDet = { 2, 3, 1, 1, 1, 1, 1.3f, 1 };
                PdfPTable tableDet = new PdfPTable(columnWidthsDet);
                tableDet.WidthPercentage = 98f;
                tableDet.DefaultCell.UseAscender = true;
                tableDet.DefaultCell.UseDescender = true;

                foreach (PrevisionEECCEntityDetalle detalle in ListDet)
                {

                    if (detalle.CAPACU == null && detalle.INTERES == null)
                    {
                        cell = new PdfPCell(new Phrase(detalle.ANO + "  " + getMesNombre(detalle.MES), font_texto_bold_8));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.HorizontalAlignment = Element.ALIGN_LEFT;
                        cell.VerticalAlignment = Element.ALIGN_CENTER;
                        cell.CellEvent = new CustomBorder(null, null, null, null);
                        tableDet.AddCell(cell);
                    }
                    else
                    {

                        cell = new PdfPCell(new Phrase(detalle.ANO + "  " + getMesNombre(detalle.MES), font_texto_8));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.HorizontalAlignment = Element.ALIGN_LEFT;
                        cell.VerticalAlignment = Element.ALIGN_CENTER;
                        cell.CellEvent = new CustomBorder(null, null, null, null);
                        tableDet.AddCell(cell);
                    }

                    cell = new PdfPCell(new Phrase(detalle.USENOM, font_texto_8));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_CENTER;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    tableDet.AddCell(cell);

                    cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", detalle.CAPACU), font_texto_8));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.VerticalAlignment = Element.ALIGN_CENTER;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    tableDet.AddCell(cell);

                    cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", detalle.INTERES), font_texto_8));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.VerticalAlignment = Element.ALIGN_CENTER;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    tableDet.AddCell(cell);

                    cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", detalle.BONUS), font_texto_8));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.VerticalAlignment = Element.ALIGN_CENTER;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    tableDet.AddCell(cell);

                    cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", detalle.APORTE), font_texto_8));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.VerticalAlignment = Element.ALIGN_CENTER;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    tableDet.AddCell(cell);

                    cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", detalle.DEVOLUC), font_texto_8));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.VerticalAlignment = Element.ALIGN_CENTER;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    tableDet.AddCell(cell);

                    cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", detalle.TOTACU), font_texto_8));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.VerticalAlignment = Element.ALIGN_CENTER;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    tableDet.AddCell(cell);


                    if (detalle.INTERES != null)
                        interes += detalle.INTERES;
                    if (detalle.BONUS != null)
                        bonus += detalle.BONUS;
                    if (detalle.APORTE != null)
                        aporte += detalle.APORTE;
                    if (detalle.DEVOLUC != null)
                        dev_aporte += detalle.DEVOLUC;
                }

                document.Add(tableDet);


                float[] columnWidthsFinal = { 2, 3, 1, 1, 1, 1, 1.3f, 1 };
                PdfPTable tableFinal = new PdfPTable(columnWidthsFinal);
                tableFinal.WidthPercentage = 98f;
                tableFinal.DefaultCell.UseAscender = true;
                tableFinal.DefaultCell.UseDescender = true;

                //fila1
                cell = new PdfPCell(new Phrase(" ", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.Colspan = 3;
                cell.CellEvent = new CustomBorder(null, null, solid, solid);
                tableFinal.AddCell(cell);

                cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", interes), font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.CellEvent = new CustomBorder(null, null, solid, solid);
                tableFinal.AddCell(cell);

                cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", bonus), font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.CellEvent = new CustomBorder(null, null, solid, solid);
                tableFinal.AddCell(cell);

                cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", aporte), font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.CellEvent = new CustomBorder(null, null, solid, solid);
                tableFinal.AddCell(cell);

                if (dev_aporte == 0)
                {
                    cell = new PdfPCell(new Phrase(" ", font_texto_8));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.VerticalAlignment = Element.ALIGN_CENTER;
                    cell.CellEvent = new CustomBorder(null, null, solid, solid);
                    tableFinal.AddCell(cell);
                }
                else
                {
                    cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", dev_aporte), font_texto_8));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.VerticalAlignment = Element.ALIGN_CENTER;
                    cell.CellEvent = new CustomBorder(null, null, solid, solid);
                    tableFinal.AddCell(cell);
                }

                cell = new PdfPCell(new Phrase(" ", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.CellEvent = new CustomBorder(null, null, solid, solid);
                tableFinal.AddCell(cell);

                document.Add(tableFinal);

                decimal? totalAcu = interes + bonus + aporte - dev_aporte;
                Paragraph parrafo2 = new Paragraph("  CAPITAL ACUMULADO A LA EMISION DE ESTE REPORTE :  S/ " + string.Format("{0:#,##0.00}", totalAcu), font_texto_bold_9);
                parrafo2.Alignment = Element.ALIGN_LEFT;
                parrafo2.SpacingAfter = 1;
                document.Add(parrafo2);

                Paragraph parrafo3 = new Paragraph("  TOTAL APORTES PENDIENTES DE PAGO S/ " + string.Format("{0:#,##0.00}", entity.MONPEN), font_texto_8);
                parrafo2.Alignment = Element.ALIGN_LEFT;
                document.Add(parrafo3);

                parrafo3 = new Paragraph("  ", font_texto_8);
                parrafo2.Alignment = Element.ALIGN_LEFT;
                document.Add(parrafo3);

                parrafo3 = new Paragraph("  ", font_texto_8);
                parrafo2.Alignment = Element.ALIGN_LEFT;
                document.Add(parrafo3);

                
                Paragraph parrafo4 = new Paragraph("  INFORMACIÓN IMPORTANTE:", font_texto_bold_8);
                parrafo2.Alignment = Element.ALIGN_LEFT;
                document.Add(parrafo4);

                Paragraph parrafo5 = new Paragraph("  a. El monto informado en su Cuenta Individual se RECALCULARÁ, dependiendo la fecha Cese definitivo registrada.", font_texto_8);
                parrafo2.Alignment = Element.ALIGN_LEFT;
                document.Add(parrafo5);

                Paragraph parrafo6 = new Paragraph("  b. Verificar en los \"DATOS LABORALES\" la fecha de su nombramiento como docente, de no ser correcta envíar la Resolución al correo\n  actualizaciondedatos@derrama.org.pe (solo para los casos de nombramiento antes del año 1997, el monto de su cuenta individual se\n  RECALCULARÁ.", font_texto_8);
                parrafo2.Alignment = Element.ALIGN_LEFT;
                document.Add(parrafo6);

                Paragraph parrafo7 = new Paragraph("  c. Si usted no aporta más de 24 meses consecutivos, su Cuenta Individual no generará rentabilidad.", font_texto_8);
                parrafo2.Alignment = Element.ALIGN_LEFT;
                document.Add(parrafo7);

                Paragraph parrafo8 = new Paragraph("  d. La Carta de Autorización del descuento y el estar al dia en sus aportes le permite imcrementar su Cuenta Individual y el derecho a los\n  beneficarios extraordinarios por Fallecimiento e Invalidez, asímismo los servicios que brinda nuestra institución.", font_texto_8);
                parrafo2.Alignment = Element.ALIGN_LEFT;
                document.Add(parrafo8);

                Paragraph parrafo9 = new Paragraph("  e. Si tuviera alguna consulta, sírvase acercarse a nuestras oficinas a nivel nacional o comunicarse al telef.: 2190200 opción 1.", font_texto_8);
                parrafo2.Alignment = Element.ALIGN_LEFT;
                document.Add(parrafo9);

                document.Close();

            }
            catch (Exception ex)
            {
                if (document != null)
                    document.Close();
            }
            
            
            PdfReader.unethicalreading = true;
            if (encrypt)
            {

                PdfReader reader = new PdfReader(arrayOutputStream_o.ToArray());
                PdfStamper stamper = new PdfStamper(reader, arrayOutputStream_e);
                stamper.SetEncryption(Encoding.ASCII.GetBytes(entity.ASODNI), null, PdfWriter.ALLOW_PRINTING, PdfWriter.ENCRYPTION_AES_128 | PdfWriter.DO_NOT_ENCRYPT_METADATA);
                stamper.Close();
                reader.Close();
                return arrayOutputStream_e;
            }
            else
            {
                return arrayOutputStream_o;
            }
           
            
        }


        public class RoundRectangle : IPdfPCellEvent
        {
            public void CellLayout(
              PdfPCell cell, Rectangle rect, PdfContentByte[] canvas
            )
            {
                PdfContentByte cb = canvas[PdfPTable.LINECANVAS];
                cb.RoundRectangle(
                  rect.Left,
                  rect.Bottom,
                  rect.Width,
                  rect.Height,
                  8 // change to adjust how "round" corner is displayed
                );
                cb.SetLineWidth(1f);
                cb.SetCMYKColorStrokeF(0f, 0f, 0f, 1f);
                cb.Stroke();
            }
        }

        private string getFormatoFecha(string fecha)
        {
            string anio = fecha.Substring(0, 4);
            string mes = fecha.Substring(4, 2);
            string formato = "";

            switch (mes)
            {
                case "01":
                    mes = "ENE";
                    formato = mes + "-" + anio;
                    break;
                case "02":
                    mes = "FEB";
                    formato = mes + "-" + anio;
                    break;
                case "03":
                    mes = "MAR";
                    formato = mes + "-" + anio;
                    break;
                case "04":
                    mes = "ABR";
                    formato = mes + "-" + anio;
                    break;
                case "05":
                    mes = "MAY";
                    formato = mes + "-" + anio;
                    break;
                case "06":
                    mes = "JUN";
                    formato = mes + "-" + anio;
                    break;
                case "07":
                    mes = "JUL";
                    formato = mes + "-" + anio;
                    break;
                case "08":
                    mes = "AGO";
                    formato = mes + "-" + anio;
                    break;
                case "09":
                    mes = "SET";
                    formato = mes + "-" + anio;
                    break;
                case "10":
                    mes = "OCT";
                    formato = mes + "-" + anio;
                    break;
                case "11":
                    mes = "NOV";
                    formato = mes + "-" + anio;
                    break;
                case "12":
                    mes = "DIC";
                    formato = mes + "-" + anio;
                    break;
            };

            return formato;

        }


        private string getMesNombre(string mes)
        {
            string formato = "";
            switch (mes)
            {
                case "01":
                    formato = "ENERO";
                    break;
                case "02":
                    formato = "FEBRERO";
                    break;
                case "03":
                    formato = "MARZO";
                    break;
                case "04":
                    formato = "ABRIL";
                    break;
                case "05":
                    formato = "MAYO";
                    break;
                case "06":
                    formato = "JUNIO";
                    break;
                case "07":
                    formato = "JULIO";
                    break;
                case "08":
                    formato = "AGOSTO";
                    break;
                case "09":
                    formato = "SETIEMBRE";
                    break;
                case "10":
                    formato = "OCTUBRE";
                    break;
                case "11":
                    formato = "NOVIEMBRE";
                    break;
                case "12":
                    formato = "DICIEMBRE";
                    break;
            };

            return formato;

        }

    }
}