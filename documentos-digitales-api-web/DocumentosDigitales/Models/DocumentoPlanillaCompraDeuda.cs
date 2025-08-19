using iTextSharp.text;
using iTextSharp.text.pdf;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class DocumentoPlanillaCompraDeuda
    {
        public static MemoryStream crearPlanillaAgendamiento(ResponseAgendamiento age)
        {
            List<AgendamientoInfo> lista = age.AGENDAMIENTOS;
            String fechaAgendamiento = "";
            byte[] firmajef = null;
            if (age.DATA != null && age.DATA.Count > 0) {
                fechaAgendamiento = age.DATA[0].FECAGE;
                firmajef = age.DATA[0].FIRMAJEF;
            }

            
            MemoryStream arrayOutputStream_o = new MemoryStream();
            Document document = new Document(PageSize.A4.Rotate());
            try {
                document.SetMargins(8, 8, 10, 10);
                
                PdfWriter writer = PdfWriter.GetInstance(document, arrayOutputStream_o);
                HeaderHRPageEvent pageEvent = new HeaderHRPageEvent();
                writer.PageEvent = pageEvent;
                document.Open();

                float[] columnWidths = {1};
                PdfPTable datos = new PdfPTable(columnWidths);
                datos.WidthPercentage = 100f;
                datos.DefaultCell.UseAscender = true;
                datos.DefaultCell.UseDescender = true;

                LineDash solid = new SolidLine();
                solid.setLineaWidth(0.5f);

                Font letra_bold = FontFactory.GetFont("Helvetica-Bold", 7F, Font.BOLD);
                Font letra_pequena = FontFactory.GetFont("Helvetica", 6F, Font.NORMAL);
                Font letra_normal = FontFactory.GetFont("Helvetica", 7F, Font.NORMAL);
                Font font_texto_firma = FontFactory.GetFont("Helvetica", 7F, Font.NORMAL);
                Font font_texto_firma_negrita = FontFactory.GetFont("Helvetica", 7F, Font.BOLD);

                Decimal total = lista.Sum(a => a.MONCOMDEU);
                string stotal = "S/ " + string.Format("{0:#,##0.00}", total);

                addCellText("LIMA     " + fechaAgendamiento, letra_normal,datos, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellText(" ", letra_normal, datos, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellText("Sr.", letra_normal, datos, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellText("Ing. Jorge Linares Galindo", letra_bold, datos, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellText("Presente.-", letra_normal, datos, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellText(" ", letra_normal, datos, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellText("Estimados Señores:", letra_normal, datos, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                //addCellText(" ", letra_normal, datos, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellText("Solicitamos a Uds. se sirvan realizar los pagos de los créditos compra de deuda, los cuales ascienden al monto todal de:", letra_normal, datos, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                //addCellText(" ", letra_normal, datos, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellText(stotal + "  NUEVOS SOLES", letra_bold, datos, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                //addCellText(" ", letra_normal, datos, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellText(" ", letra_normal, datos, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellText("Se adjunta la relación de pagos por el servicio de compra de deuda para atender según fecha de cita:", letra_normal, datos, Element.ALIGN_TOP, Element.ALIGN_LEFT);

                PdfPTable planilla = null;
                float[] widths_age = { 
                    0.5f,//N°
                    1,//Fecha
                    2,//Nombre
                    1,//DNI
                    2,//Ent Ban
                    2,//Ent Rec
                    1,//Fecha
                    1,//Hora
                    2,//Lugar
                    1,//Boveda
                    1//Monto
                };
                planilla = new PdfPTable(widths_age);
                planilla.WidthPercentage = 100f;
                planilla.DefaultCell.UseAscender = true;
                planilla.DefaultCell.UseDescender = true;
                planilla.SpacingBefore = 2;

                addCellHeader("N°", letra_normal, planilla, Element.ALIGN_TOP, Element.ALIGN_CENTER);
                addCellHeader("Fecha Crédito", letra_normal, planilla, Element.ALIGN_TOP, Element.ALIGN_CENTER);
                addCellHeader("Apellidos y Nombres", letra_normal, planilla, Element.ALIGN_TOP, Element.ALIGN_CENTER);
                addCellHeader("DNI", letra_normal, planilla, Element.ALIGN_TOP, Element.ALIGN_CENTER);
                addCellHeader("Institución Financiera", letra_normal, planilla, Element.ALIGN_TOP, Element.ALIGN_CENTER);
                addCellHeader("Institución Recaudadora", letra_normal, planilla, Element.ALIGN_TOP, Element.ALIGN_CENTER);
                addCellHeader("Fecha", letra_normal, planilla, Element.ALIGN_TOP, Element.ALIGN_CENTER);
                addCellHeader("Hora", letra_normal, planilla, Element.ALIGN_TOP, Element.ALIGN_CENTER);
                addCellHeader("Lugar", letra_normal, planilla, Element.ALIGN_TOP, Element.ALIGN_CENTER);
                addCellHeader("Bóveda", letra_normal, planilla, Element.ALIGN_TOP, Element.ALIGN_CENTER);
                addCellHeader("Monto por Pagar S/", letra_normal, planilla, Element.ALIGN_TOP, Element.ALIGN_CENTER);

                lista.ForEach(a => {
                    addCellText(((int)a.REG)+"", letra_pequena, planilla, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                    addCellText(a.CREFOTORG + "", letra_pequena, planilla, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                    addCellText(a.ASOAPENOM + "", letra_pequena, planilla, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                    addCellText(a.ASODNI + "", letra_pequena, planilla, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                    addCellText(a.ENTFIN + "", letra_pequena, planilla, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                    addCellText(a.ENTREC + "", letra_pequena, planilla, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                    addCellText(a.FECHACITA + "", letra_pequena, planilla, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                    addCellText(a.HORACITA + "", letra_pequena, planilla, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                    addCellText(a.LUGARCITA + "", letra_pequena, planilla, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                    addCellText(a.DESBOV + "", letra_pequena, planilla, Element.ALIGN_TOP, Element.ALIGN_LEFT);

                    string monto = string.Format("{0:#,##0.00}", a.MONCOMDEU);
                    addCellText(monto + "", letra_pequena, planilla, Element.ALIGN_TOP, Element.ALIGN_RIGHT);
                });
                addCellText("", letra_pequena, planilla, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellText("", letra_pequena, planilla, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellText("", letra_pequena, planilla, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellText("", letra_pequena, planilla, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellText("", letra_pequena, planilla, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellText("", letra_pequena, planilla, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellText("", letra_pequena, planilla, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellText("", letra_pequena, planilla, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellText("", letra_pequena, planilla, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellText("", letra_pequena, planilla, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellText(stotal, letra_bold, planilla, Element.ALIGN_TOP, Element.ALIGN_RIGHT);

                
                PdfPTable footer = new PdfPTable(columnWidths);
                footer.WidthPercentage = 100f;
                footer.DefaultCell.UseAscender = true;
                footer.DefaultCell.UseDescender = true;
                footer.SpacingBefore = 2;

                addCellText("Es oportuno reiterarles los sentimientos de nuestra especial consideración.", letra_normal, footer, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellText(" ", letra_normal, footer, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellText("Cordialmente,", letra_normal, footer, Element.ALIGN_TOP, Element.ALIGN_LEFT);

                float[] widths_signature = { 0.2f, 0.8f };
                PdfPTable signature = new PdfPTable(widths_signature);
                
                footer.DefaultCell.UseAscender = true;
                footer.DefaultCell.UseDescender = true;
                footer.SpacingBefore = 2;

                addCellImage(firmajef, signature, Element.ALIGN_MIDDLE, Element.ALIGN_CENTER);
                addCellText(" ", letra_normal, signature, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellText("Iván Huertas Gastiaburu", letra_bold, signature, Element.ALIGN_TOP, Element.ALIGN_CENTER);
                addCellText(" ", letra_normal, signature, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellText("Gerente de DM Créditos", letra_bold, signature, Element.ALIGN_TOP, Element.ALIGN_CENTER);
                addCellText(" ", letra_normal, signature, Element.ALIGN_TOP, Element.ALIGN_LEFT);

                document.Add(datos);
                document.Add(planilla);
                document.Add(footer);
                document.Add(signature);
                document.Close();
            } catch (Exception ex) 
            {
                throw ex;
            }
            return arrayOutputStream_o;
        }

        private static void addCellImage(byte[] image, PdfPTable table, int verticalAlign, int horizontalAlign)
        {
            PdfPCell cell = null;
            if (image != null)
            {
                Image imageX = Image.GetInstance(image);
                imageX.ScaleToFit(200, 65);
                cell = new PdfPCell(imageX);
            }else {
                cell = new PdfPCell();
            }
            
            cell.Border = PdfPCell.NO_BORDER;
            cell.VerticalAlignment = verticalAlign;
            cell.HorizontalAlignment = horizontalAlign;
            cell.CellEvent = new CustomBorder(null, null, null, null);
            cell.FixedHeight = 75;
            table.AddCell(cell);

        }

        private static void addCellText(String texto, Font font, PdfPTable table, int verticalAlign, int horizontalAlign) {
            PdfPCell cell_2 = new PdfPCell(new Phrase(texto, font));
            cell_2.Border = PdfPCell.NO_BORDER;
            cell_2.VerticalAlignment = verticalAlign;
            cell_2.HorizontalAlignment = horizontalAlign;
            cell_2.CellEvent = new CustomBorder(null, null, null, null);
            table.AddCell(cell_2);

        }

        private static void addCellHeader(String texto, Font font, PdfPTable table, int verticalAlign, int horizontalAlign)
        {
            PdfPCell cell_2 = new PdfPCell(new Phrase(texto, font));
            cell_2.Border = PdfPCell.NO_BORDER;
            cell_2.BackgroundColor = new BaseColor(231, 230, 230);
            cell_2.VerticalAlignment = verticalAlign;
            cell_2.HorizontalAlignment = horizontalAlign;
            cell_2.CellEvent = new CustomBorder(null, null, null, null);
            table.AddCell(cell_2);

        }
    }
}