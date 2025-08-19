using iTextSharp.text;
using iTextSharp.text.pdf;
using Microsoft.Ajax.Utilities;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Web;
using System.Xml.Linq;

namespace DocumentosDigitales.Models
{
    public class DocumentoAutorizacionRecojoCheque : DocumentoGenerico
    {
        public MemoryStream crear(AutorizacionRecojoCheque data) 
        { 
            MemoryStream stream = new MemoryStream();
            Document document = new Document(PageSize.A4.Rotate());
            try {
                LineDash solid = new SolidLine();
                solid.setLineaWidth(0.5f);

                document.SetMargins(40, 40, 20, 20);
                PdfWriter writer = PdfWriter.GetInstance(document, stream);
                HeaderPAPageEvent pageEvent = new HeaderPAPageEvent();
                writer.PageEvent = pageEvent;
                document.Open();

                Font font_titulo = FontFactory.GetFont("Helvetica", 12F, Font.BOLD);
                Font font_texto = FontFactory.GetFont("Helvetica", 11F, Font.NORMAL);
                Font font_texto_bold = FontFactory.GetFont("Helvetica", 11F, Font.BOLD);

                Font font_table_header = FontFactory.GetFont("Helvetica", 9F, Font.BOLD);
                Font font_table_cell = FontFactory.GetFont("Helvetica", 7F, Font.NORMAL);

                Paragraph parrafo = new Paragraph("Jesús María, " + data.DATOS[0].FECINF.ToLower(), font_texto);
                parrafo.Alignment = Element.ALIGN_RIGHT;
                parrafo.SpacingAfter = 20;
                document.Add(parrafo);

                parrafo = new Paragraph("AUTORIZACIÓN DE DESEMBOLSO DE CREDITOS CD VÍA EMISION DE CHEQUE DE GERENCIA PARA COMPRA DE DEUDA EN AGENCIAS BCP", font_titulo);
                parrafo.Alignment = Element.ALIGN_CENTER;
                parrafo.SpacingAfter = 30;
                document.Add(parrafo);

                parrafo = new Paragraph("OFICIO N°: ", font_texto);
                parrafo.Add(new Chunk(data.DATOS[0].OFICIO, font_texto));
                parrafo.Add(new Chunk("-DM-EC Sede Central", font_texto));

                parrafo.Alignment = Element.ALIGN_LEFT;
                parrafo.SpacingAfter = 10;
                document.Add(parrafo);
                /*
                float[] columnWidths = { 0.3f,0.7f };
                PdfPTable datos = new PdfPTable(columnWidths);
                datos.WidthPercentage = 100f;
                datos.DefaultCell.UseAscender = true;
                datos.DefaultCell.UseDescender = true;
                
                addCellText("N° Aut. : ", font_texto, datos, Element.ALIGN_MIDDLE, Element.ALIGN_RIGHT);
                addCellText(data.DATOS[0].NUMAUT, font_texto_bold, datos, Element.ALIGN_MIDDLE, Element.ALIGN_LEFT);

                addCellText("Fecha : ", font_texto, datos, Element.ALIGN_MIDDLE, Element.ALIGN_RIGHT);
                addCellText(data.DATOS[0].FECAUT, font_texto_bold, datos, Element.ALIGN_MIDDLE, Element.ALIGN_LEFT);

                addCellText("N° Oficio : ", font_texto, datos, Element.ALIGN_MIDDLE, Element.ALIGN_RIGHT);
                addCellText(data.DATOS[0].OFICIO, font_texto_bold, datos, Element.ALIGN_MIDDLE, Element.ALIGN_LEFT);

                addCellText("Total : ", font_texto, datos, Element.ALIGN_MIDDLE, Element.ALIGN_RIGHT);
                addCellText(data.DATOS[0].TOTAL.ToString("C2", new CultureInfo("es-PE")), font_texto_bold, datos, Element.ALIGN_MIDDLE, Element.ALIGN_LEFT);
                */
                //DETALLE DE CHEQUES
                PdfPTable cheques = null;
                float[] widths_age = {
                    0.3f,//N°
                    0.5f,//DNI
                    2,//Docente
                    2,//Agencia
                    2.2f,//Dirección
                    1,//Monto
                    
                };
                cheques = new PdfPTable(widths_age);
                cheques.WidthPercentage = 100f;
                cheques.DefaultCell.UseAscender = true;
                cheques.DefaultCell.UseDescender = true;
                cheques.SpacingBefore = 20;

                addCellHeader("N°", font_table_header, cheques, Element.ALIGN_TOP, Element.ALIGN_CENTER);
                addCellHeader("DNI", font_table_header, cheques, Element.ALIGN_TOP, Element.ALIGN_CENTER);
                addCellHeader("DOCENTE", font_table_header, cheques, Element.ALIGN_TOP, Element.ALIGN_CENTER);
                addCellHeader("AGENCIA BCP", font_table_header, cheques, Element.ALIGN_TOP, Element.ALIGN_CENTER);
                addCellHeader("DIRECCIÓN BCP", font_table_header, cheques, Element.ALIGN_TOP, Element.ALIGN_CENTER);
                addCellHeader("MONTO CD", font_table_header, cheques, Element.ALIGN_TOP, Element.ALIGN_CENTER);

                data.LISTA.ForEach(a => {
                    addCellText(((int)a.REG) + "", font_table_cell, cheques, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                    addCellText(a.ASODNI + "", font_table_cell, cheques, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                    addCellText(a.ASOAPENOM + "", font_table_cell, cheques, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                    addCellText(a.NOMAGE + "", font_table_cell, cheques, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                    addCellText(a.DIRAGE + "\n" + a.UBIGEO, font_table_cell, cheques, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                    addCellText(a.MONTO.ToString("C2", new CultureInfo("es-PE")) + "", font_table_cell, cheques, Element.ALIGN_TOP, Element.ALIGN_RIGHT);
                });

                //document.Add(datos);
                document.Add(cheques);
                
                float[] widthsTotal = {0.25f,0.25f,0.5F};
                PdfPTable tableTotal = new PdfPTable(widthsTotal);
                addCellText("Total de créditos otorgados:",font_texto, tableTotal, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellText( data.LISTA.Length + "", font_texto_bold, tableTotal, Element.ALIGN_TOP, Element.ALIGN_RIGHT);
                addCellText("", font_table_cell, tableTotal, Element.ALIGN_TOP, Element.ALIGN_LEFT);

                addCellText("Total Monto (S/):", font_texto, tableTotal, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellText(data.DATOS[0].TOTAL.ToString("C2", new CultureInfo("es-PE")), font_texto_bold, tableTotal, Element.ALIGN_TOP, Element.ALIGN_RIGHT);
                addCellText("", font_table_cell, tableTotal, Element.ALIGN_TOP, Element.ALIGN_LEFT);

                document.Add(tableTotal);
                document.Add(obtenerTablaFirma());

                document.Close();
            }
            catch(Exception ex)
            {

            }
            return stream;
        }


        private static PdfPTable obtenerTablaFirma() {
            //----------------------------------------------
            Font font_texto_bold = FontFactory.GetFont("Helvetica", 11F, Font.BOLD);
            LineDash solid = new SolidLine();
            solid.setLineaWidth(0.5f);

            float[] columnWidths_f = { 2, 2, 2, 1 };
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

            return table_f;

        }
    }
}