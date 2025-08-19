using iTextSharp.text;
using iTextSharp.text.pdf;
using iTextSharp.text.pdf.codec.wmf;
using iTextSharp.text.pdf.draw;
using Org.BouncyCastle.Asn1.Ocsp;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web;
using System.Web.Helpers;
using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;

namespace DocumentosDigitales.Models
{
    public class DocumentoLiqEstadoCuenta
    {
        public MemoryStream DocLiqEstadoCuenta(LidCronoCredCab cabecera) {
            MemoryStream arrayOutputStream_o = new MemoryStream();
            Document document = new Document(PageSize.A4);
            try
            {
                Font letra_titulo = FontFactory.GetFont("Arial", 16F, Font.BOLD);
                //Font letra_pequena = FontFactory.GetFont("Helvetica", 6F, Font.NORMAL);
                Font letra_normal = FontFactory.GetFont("Arial", 10F, Font.NORMAL);
                Font letra_normal_negrita = FontFactory.GetFont("Arial", 10F, Font.BOLD);
                Font letra_notas_Verdana = FontFactory.GetFont("Verdana", 7F, Font.NORMAL);
                Font font_texto_firma = FontFactory.GetFont("Arial", 10F, Font.NORMAL);
                Font font_texto_firma_negrita = FontFactory.GetFont("Arial", 10F, Font.BOLD);
                LineDash solid = new SolidLine();
                solid.setLineaWidth(0.5f);


                document.SetMargins(20, 20, 90, 10);
                PdfWriter writer = PdfWriter.GetInstance(document, arrayOutputStream_o);
                PreCabecera objCab = new PreCabecera();
                objCab.FECHA = cabecera.FECHA;
                objCab.HORA= cabecera.HORA;
                writer.PageEvent = new HeaderNAPageEventV4(objCab);
                document.Open();

                //BaseColor color_principal=new BaseColor(0, 114, 188);
                Font letra_comunicado = FontFactory.GetFont("Arial", 11F, Font.BOLD);

                Paragraph parag = new Paragraph("ESTADO DE CUENTA DE CRÉDITOS AL: " + cabecera.FECHA, letra_titulo);
                parag.SpacingAfter = 12;
                parag.Alignment = Element.ALIGN_CENTER;                
                document.Add(parag);

                LineSeparator ls = new LineSeparator(0.05f, 100f, BaseColor.BLACK, 1, 1); // Adjust thickness and width as needed
                document.Add(ls);

                float[] columnWidths = { 0.5f, 0.1f, 0.5f, 0.2f, 0.1f, 1.8f };
                PdfPTable datos = new PdfPTable(columnWidths);
                datos.WidthPercentage = 100f;
                datos.SpacingBefore = 5;                
                datos.DefaultCell.UseAscender = true;
                datos.DefaultCell.UseDescender = true;

               
                PdfPCell cell = new PdfPCell(new Phrase("Código Modular" , letra_normal_negrita));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(":" , letra_normal_negrita));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(cabecera.ASOCODMOD, letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("UGEL" , letra_normal_negrita));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", letra_normal_negrita));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(cabecera.UGEL ,letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.Colspan = 4;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                //--
                cell = new PdfPCell(new Phrase("Señor(a)", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(cabecera.ASOAPENOMDNI, letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.Colspan = 4;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);               
                
                document.Add(datos);

                ls = new LineSeparator(0.05f, 100f, BaseColor.BLACK, 1, -7); // Adjust thickness and width as needed
                document.Add(ls);

                parag = new Paragraph("*** EL DOCENTE ***", letra_titulo);
                parag.SpacingAfter = 12;
                parag.SpacingBefore = 12;
                parag.Alignment = Element.ALIGN_CENTER;
                document.Add(parag);

                parag = new Paragraph("*** NO REGISTRA CRÉDITOS PENDIENTES A LA FECHA DE HOY ***", letra_titulo);
                parag.SpacingAfter = 12;
                parag.Alignment = Element.ALIGN_CENTER;
                document.Add(parag);

                ls = new LineSeparator(0.05f, 100f, BaseColor.BLACK, 1, -7); // Adjust thickness and width as needed
                document.Add(ls);

                float[]  columnWidthsF = {0.5f, 2f, 9 };
                datos = new PdfPTable(columnWidthsF);
                datos.WidthPercentage = 100f;
                datos.SpacingBefore = 100;
                datos.DefaultCell.UseAscender = true;
                datos.DefaultCell.UseDescender = true;


                cell = new PdfPCell(new Phrase(" ", letra_normal_negrita));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", letra_normal_negrita));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, solid);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", letra_normal_negrita));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                //--
                cell = new PdfPCell(new Phrase(" ", letra_normal_negrita));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Analista", letra_normal_negrita));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", letra_normal_negrita));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);                

                document.Add(datos);

                document.Close();
            }
            catch (Exception ex)
            {
                throw ex;
            }

            


            return arrayOutputStream_o;
        }

        

    }
}