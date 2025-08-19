using iTextSharp.text;
using iTextSharp.text.pdf;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class DocumentoFormacionAutorizacionDesembolso: DocumentoGenerico
    {
        public MemoryStream crear(CreditoEntity credito, bool facial = false)
        {
            MemoryStream outputStream = new MemoryStream();
            Document document = new Document(PageSize.A4);

            try
            {

                document.SetMargins(20, 20, 15, 15);
                PdfWriter writer = PdfWriter.GetInstance(document, outputStream);
                HeaderPAPageEvent pageEvent = new HeaderPAPageEvent();
                writer.PageEvent = pageEvent;
                document.Open();
                /**********************************************************************/
                Paragraph parrafo = null;

                parrafo = new Paragraph("AUTORIZACIÓN DE DESEMBOLSO", font_titulo);
                parrafo.Alignment = Element.ALIGN_CENTER;
                parrafo.SpacingBefore = 20;
                document.Add(parrafo);

                parrafo = new Paragraph("Mediante la presente instruyo y autorizo en forma irrevocable a Derrama Magisterial, para que en mi nombre y representación y con cargo al monto del crédito N° ", font_texto);
                parrafo.Add(new Chunk(credito.CREDID, font_texto));
                parrafo.Add(new Chunk(", producto del Convenio de Formación suscrito con Derrama Magisterial, emita la/las órdenes de pago correspondientes a favor de la(s) institucion(es) educativas para la cancelación del programa educativo según el detalle siguiente:", font_texto));
                parrafo.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo.SpacingBefore = 20;
                document.Add(parrafo);

                float[] columnWidth = { 1 };
                PdfPTable table = new PdfPTable(columnWidth);

                table.WidthPercentage = 100f;
                table.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;
                table.SpacingBefore = 20;

                addCellHeader("IMPORTE DEL MONTO OTORGADO", font_table_header, table, Element.ALIGN_TOP, Element.ALIGN_LEFT, new CustomBorder(solid, solid, solid, solid),5);

                float[] child1columnWidth = { 0.05f, 0.3f, 0.65f };
                PdfPTable childTable = new PdfPTable(child1columnWidth);

                childTable.WidthPercentage = 100f;
                childTable.DefaultCell.UseAscender = true;
                childTable.DefaultCell.UseDescender = true;
                childTable.SpacingBefore = 5;
                childTable.SpacingAfter = 5;

                addCellText("S/", font_texto, childTable, Element.ALIGN_CENTER, Element.ALIGN_CENTER);
                addCellText(string.Format("{0:#,##0.00}", credito.CREMTOOTOR), font_texto, childTable, Element.ALIGN_CENTER, Element.ALIGN_RIGHT, new CustomBorder(solid, solid, null, solid));
                addCellText("", font_texto, childTable, Element.ALIGN_CENTER, Element.ALIGN_CENTER);
                addCellTable(childTable, table, Element.ALIGN_CENTER, Element.ALIGN_CENTER, new CustomBorder(solid, solid, solid, solid));

                addCellHeader("DATOS DE PROGRAMA EDUCATIVO A CANCELAR (*)", font_table_header, table, Element.ALIGN_TOP, Element.ALIGN_LEFT, new CustomBorder(solid, solid, solid, solid), 5);
                float[] child2columnWidth = { 0.5f, 0.05f, 0.45f };
                PdfPTable child2Table = new PdfPTable(child2columnWidth);

                child2Table.WidthPercentage = 100f;
                child2Table.DefaultCell.UseAscender = true;
                child2Table.DefaultCell.UseDescender = true;
                child2Table.SpacingBefore = 5;
                child2Table.SpacingAfter = 5;

                addCellText("INSTITUCIÓN/RAZÓN SOCIAL", font_texto, child2Table, Element.ALIGN_CENTER, Element.ALIGN_LEFT);
                addCellText("", font_texto, child2Table, Element.ALIGN_CENTER, Element.ALIGN_LEFT);
                addCellText("IMPORTE DEL PROGRAMA EDUCATIVO", font_texto, child2Table, Element.ALIGN_CENTER, Element.ALIGN_CENTER);

                addCellText(credito.CF_INSTITUCION, font_texto, child2Table, Element.ALIGN_CENTER, Element.ALIGN_LEFT, new CustomBorder(solid, solid, null, solid));
                addCellText("S/", font_texto, child2Table, Element.ALIGN_CENTER, Element.ALIGN_LEFT, new CustomBorder(solid, solid, null, solid));
                addCellText(string.Format("{0:#,##0.00}", credito.CF_IMPORTE), font_texto, child2Table, Element.ALIGN_CENTER, Element.ALIGN_RIGHT, new CustomBorder(solid, solid, null, solid));

                addCellText("TIPO PROGRAMA EDUCATIVO", font_texto, child2Table, Element.ALIGN_CENTER, Element.ALIGN_LEFT);
                addCellText("", font_texto, child2Table, Element.ALIGN_CENTER, Element.ALIGN_LEFT);
                addCellText("NOMBRE DEL PROGRAMA EDUCATIVO", font_texto, child2Table, Element.ALIGN_CENTER, Element.ALIGN_CENTER);

                addCellText(credito.CF_TIPO_PROGRAMA, font_texto, child2Table, Element.ALIGN_CENTER, Element.ALIGN_LEFT, new CustomBorder(solid, solid, null, solid));
                addCellText("", font_texto, child2Table, Element.ALIGN_CENTER, Element.ALIGN_LEFT);
                addCellText(credito.CF_NOMBRE_PROGRAMA, font_texto, child2Table, Element.ALIGN_CENTER, Element.ALIGN_LEFT, new CustomBorder(solid, solid, null, solid));

                addCellTable(child2Table, table, Element.ALIGN_CENTER, Element.ALIGN_CENTER, new CustomBorder(solid, solid, solid, solid));

                document.Add(table);

                parrafo = new Paragraph("(*) De acuerdo con los términos y condiciones del Convenio Formación, El DOCENTE declara que la elección del PROGRAMA EDUCATIVO ha sido efectuada directa y exclusivamente por él, dando la conformidad al monto a desembolsar. En ese sentido, el suscrito a deslinda a Derrama Magisterial de todo tipo de responsabilidad, en caso de falsedad o error en los datos consignados.", font_texto);
                parrafo.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo.SpacingBefore = 20;
                document.Add(parrafo);
                /*********************************** firma *************************/

                float[] columnWidthsF = { 2, 0.5f, 2 };
                PdfPTable tableFirma = new PdfPTable(columnWidthsF);
                tableFirma.WidthPercentage = 95f;
                tableFirma.DefaultCell.UseAscender = true;
                tableFirma.DefaultCell.UseDescender = true;
                tableFirma.SpacingBefore = 20;
                
                addCellTable(getTableFirmaDerrama(), tableFirma, Element.ALIGN_CENTER, Element.ALIGN_CENTER, null);
                addCellText("", font_texto, tableFirma, Element.ALIGN_CENTER, Element.ALIGN_CENTER);
                if (facial)
                {
                    addCellTable(getTableFirmaBiometrica(credito), tableFirma, Element.ALIGN_CENTER, Element.ALIGN_CENTER, null);
                }
                else {
                    addCellTable(getTableFirmaManual(credito.ASODNI), tableFirma, Element.ALIGN_CENTER, Element.ALIGN_CENTER, null);
                }

                document.Add(tableFirma);

                /**********************************************************************/
                document.Close();
            }
            catch (Exception ex)
            {

            }
            return outputStream;
        }

        private PdfPTable getTableFirmaDerrama()
        {
            float[] column_widths = { 1 };
            PdfPTable table = new PdfPTable(column_widths);
            table.WidthPercentage = 100f;
            table.DefaultCell.UseAscender = true;
            table.DefaultCell.UseDescender = true;

            PdfPCell cell = new PdfPCell();
            cell.Border = PdfPCell.NO_BORDER;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            cell.HorizontalAlignment = Element.ALIGN_RIGHT;
            cell.FixedHeight = 55;
            cell.CellEvent = new CustomBorder(null, null, null, solid);
            table.AddCell(cell);

            cell = new PdfPCell(new Phrase("DERRAMA MAGISTERIAL", font_texto));
            cell.Border = PdfPCell.NO_BORDER;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            cell.HorizontalAlignment = Element.ALIGN_RIGHT;
            cell.FixedHeight = 55;
            cell.CellEvent = new CustomBorder(null, null, null, null);
            table.AddCell(cell);

            return table;
        }


        private PdfPTable getTableFirmaManual(String dni) {
            float[] column_widths = { 1 };
            PdfPTable table = new PdfPTable(column_widths);
            table.WidthPercentage = 100f;
            table.DefaultCell.UseAscender = true;
            table.DefaultCell.UseDescender = true;

            PdfPCell cell = new PdfPCell();
            cell.Border = PdfPCell.NO_BORDER;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            cell.HorizontalAlignment = Element.ALIGN_RIGHT;
            cell.FixedHeight = 55;
            cell.CellEvent = new CustomBorder(null, null, null, solid);
            table.AddCell(cell);

            cell = new PdfPCell(new Phrase("FIRMA DEL DOCENTE TITULAR\nDNI:" + dni, font_texto));
            cell.Border = PdfPCell.NO_BORDER;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            cell.HorizontalAlignment = Element.ALIGN_RIGHT;
            cell.CellEvent = new CustomBorder(null, null, null, null);
            table.AddCell(cell);

            return table;
        }

        private PdfPTable getTableFirmaBiometrica(CreditoEntity credito) {
            Font font_texto_firma = FontFactory.GetFont("Arial", 10F, Font.NORMAL);
            Font font_texto_firma_negrita = FontFactory.GetFont("Arial", 10F, Font.BOLD);

            float[] column_widths = { 3, 1 };
            PdfPTable table_imagen = new PdfPTable(column_widths);
            table_imagen.WidthPercentage = 100f;
            table_imagen.DefaultCell.UseAscender = true;
            table_imagen.DefaultCell.UseDescender = true;

            PdfPCell cell = new PdfPCell(new Phrase("FIRMA ELECTRÓNICA", font_texto_firma_negrita));
            cell.Border = PdfPCell.NO_BORDER;
            cell.CellEvent = new CustomBorder(solid, null, solid, null);
            table_imagen.AddCell(cell);

            
            if (credito.FOTO != null)
            {
                Image image = Image.GetInstance(credito.FOTO);
                image.ScaleToFit(50, 200);
                cell = new PdfPCell(image);
            }
            else {
                cell = new PdfPCell();
            }
            cell.Border = PdfPCell.NO_BORDER;
            cell.CellEvent = new CustomBorder(null, solid, solid, solid);
            cell.Rowspan = 5;
            cell.Padding = 2;
            table_imagen.AddCell(cell);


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

            return table_imagen;
        }

    }
}