using iTextSharp.text.pdf;
using iTextSharp.text;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class DocumentoGenericoV2
    {
        protected LineDash solid { get; set; }
        protected Font font_titulo;
        protected Font font_titulo2;
        protected Font font_texto { get; set; }
        protected Font font_texto_cursiva { get; set; }
        protected Font font_texto_bold { get; set; }
        protected Font font_table_header { get; set; }
        protected Font font_table_cell { get; set; }
        protected Font font_texto_firma { get; set; }
        protected Font font_texto_firma_negrita { get; set; }
        protected Font font_texto_bold_cursiva_7 { get; set; }
        protected Font font_texto_cursiva_7 { get; set; }

        public DocumentoGenericoV2()
        {
            solid = new SolidLine();
            solid.setLineaWidth(0.5f);

            font_titulo = FontFactory.GetFont("Helvetica", 10F, Font.BOLD);
            font_titulo2 = FontFactory.GetFont("Helvetica", 12F, Font.BOLD);
            font_texto = FontFactory.GetFont("Helvetica", 9F, Font.NORMAL);
            font_texto_cursiva = FontFactory.GetFont("Helvetica", 9F, Font.ITALIC);
            font_texto_bold = FontFactory.GetFont("Helvetica", 9F, Font.BOLD);
            font_table_header = FontFactory.GetFont("Helvetica", 9F, Font.BOLD);
            font_table_cell = FontFactory.GetFont("Helvetica", 7F, Font.NORMAL);
            font_texto_firma = FontFactory.GetFont("Arial", 10F, Font.NORMAL);
            font_texto_firma_negrita = FontFactory.GetFont("Arial", 10F, Font.BOLD);
        }

        protected void addCellImage(byte[] image, PdfPTable table, int verticalAlign, int horizontalAlign)
        {
            Image imageX = null;
            imageX = Image.GetInstance(image);
            imageX.ScaleToFit(200, 65);
            PdfPCell cell = new PdfPCell(imageX);

            cell.Border = PdfPCell.NO_BORDER;
            cell.VerticalAlignment = verticalAlign;
            cell.HorizontalAlignment = horizontalAlign;
            cell.CellEvent = new CustomBorder(null, null, null, null);
            cell.FixedHeight = 75;
            table.AddCell(cell);

        }



        protected void addCellHeader(String texto, Font font, PdfPTable table, int verticalAlign, int horizontalAlign)
        {
            PdfPCell cell_2 = new PdfPCell(new Phrase(texto, font));
            cell_2.Border = PdfPCell.NO_BORDER;
            cell_2.BackgroundColor = new BaseColor(231, 230, 230);
            cell_2.VerticalAlignment = verticalAlign;
            cell_2.HorizontalAlignment = horizontalAlign;
            cell_2.CellEvent = new CustomBorder(null, null, null, null);
            table.AddCell(cell_2);

        }

        protected void addCellHeader(String texto, Font font, PdfPTable table, int verticalAlign, int horizontalAlign, CustomBorder customBorder, int padding)
        {
            PdfPCell cell_2 = new PdfPCell(new Phrase(texto, font));
            cell_2.Border = PdfPCell.NO_BORDER;
            cell_2.BackgroundColor = new BaseColor(231, 230, 230);
            cell_2.VerticalAlignment = verticalAlign;
            cell_2.HorizontalAlignment = horizontalAlign;
            cell_2.CellEvent = customBorder;
            cell_2.Padding = padding;
            table.AddCell(cell_2);
        }

        protected void addCellText(String texto, Font font, PdfPTable table, int verticalAlign, int horizontalAlign, CustomBorder customBorder)
        {
            PdfPCell cell_2 = new PdfPCell(new Phrase(texto, font));
            cell_2.Border = PdfPCell.NO_BORDER;
            cell_2.VerticalAlignment = verticalAlign;
            cell_2.HorizontalAlignment = horizontalAlign;
            cell_2.CellEvent = customBorder;
            table.AddCell(cell_2);

        }

        protected void addCellText(String texto, Font font, PdfPTable table, int verticalAlign, int horizontalAlign, CustomBorder customBorder, int colspan, int rowspan)
        {
            PdfPCell cell_2 = new PdfPCell(new Phrase(texto, font));
            cell_2.Border = PdfPCell.NO_BORDER;
            cell_2.VerticalAlignment = verticalAlign;
            cell_2.HorizontalAlignment = horizontalAlign;
            cell_2.CellEvent = customBorder;
            cell_2.Colspan = colspan;
            cell_2.Rowspan = rowspan;
            table.AddCell(cell_2);

        }

        protected void addCellText(String texto, Font font, PdfPTable table, int verticalAlign, int horizontalAlign)
        {
            PdfPCell cell_2 = new PdfPCell(new Phrase(texto, font));
            cell_2.Border = PdfPCell.NO_BORDER;
            cell_2.VerticalAlignment = verticalAlign;
            cell_2.HorizontalAlignment = horizontalAlign;
            cell_2.CellEvent = new CustomBorder(null, null, null, null);
            table.AddCell(cell_2);

        }

        protected void addCellText(String texto, Font font, PdfPTable table, int verticalAlign, int horizontalAlign, int colspan)
        {
            PdfPCell cell_2 = new PdfPCell(new Phrase(texto, font));
            cell_2.Border = PdfPCell.NO_BORDER;
            cell_2.VerticalAlignment = verticalAlign;
            cell_2.HorizontalAlignment = horizontalAlign;
            cell_2.CellEvent = new CustomBorder(null, null, null, null);
            cell_2.Colspan = colspan;
            table.AddCell(cell_2);

        }

        protected void addCellTable(PdfPTable childTable, PdfPTable table, int verticalAlign, int horizontalAlign)
        {
            PdfPCell cell = new PdfPCell(childTable);
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = verticalAlign;
            cell.VerticalAlignment = horizontalAlign;
            cell.CellEvent = new CustomBorder(null, null, null, null);
            cell.Padding = 5;
            table.AddCell(cell);

        }

        protected void addCellTable(PdfPTable childTable, PdfPTable table, int verticalAlign, int horizontalAlign, CustomBorder customBorder)
        {
            PdfPCell cell = new PdfPCell(childTable);
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = verticalAlign;
            cell.VerticalAlignment = horizontalAlign;
            cell.CellEvent = customBorder;
            cell.Padding = 5;
            table.AddCell(cell);

        }

        protected void addCellTable(PdfPTable childTable, PdfPTable table, int verticalAlign, int horizontalAlign, CustomBorder customBorder, int colspan)
        {
            PdfPCell cell = new PdfPCell(childTable);
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = verticalAlign;
            cell.VerticalAlignment = horizontalAlign;
            cell.CellEvent = customBorder;
            cell.Padding = 5;
            cell.Colspan = colspan;
            table.AddCell(cell);

        }

        protected void addCellParagraph(Paragraph parrafo, PdfPTable table, int verticalAlign, int horizontalAlign)
        {
            PdfPCell cell = new PdfPCell(parrafo);
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = horizontalAlign;
            cell.VerticalAlignment = verticalAlign;
            cell.Padding = 5;
            table.AddCell(cell);

        }

        protected void addCellParagraph(Paragraph parrafo, PdfPTable table)
        {
            PdfPCell cell = new PdfPCell(parrafo);
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            table.AddCell(cell);

        }

        protected void addCellParagraph(Paragraph parrafo, PdfPTable table, int colspan)
        {
            PdfPCell cell = new PdfPCell(parrafo);
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.Colspan = colspan;
            table.AddCell(cell);

        }


        protected void addCellText(String texto, Font font, PdfPTable table, PdfPCellConfig config)
        {
            PdfPCell cell = new PdfPCell(new Phrase(texto, font));
            cell.Border = config.Border;
            cell.VerticalAlignment = config.VerticalAlignment;
            cell.HorizontalAlignment = config.HorizontalAlignment;
            cell.CellEvent = config.CustomBorder;
            cell.Colspan = config.Colspan;
            cell.Rowspan = config.Rowspan;
            if (config.Padding > 0)
            {
                cell.Padding = config.Padding;
            }
            else
            {
                cell.PaddingLeft = config.PaddingLeft;
                cell.PaddingRight = config.PaddingRight;
                cell.PaddingTop = config.PaddingTop;
                cell.PaddingBottom = config.PaddingBottom;
            }
            table.AddCell(cell);

        }

        protected void addCellTable(PdfPTable childTable, PdfPTable table, PdfPCellConfig config)
        {
            PdfPCell cell = new PdfPCell(childTable);
            cell.Border = config.Border;
            cell.VerticalAlignment = config.VerticalAlignment;
            cell.HorizontalAlignment = config.HorizontalAlignment;
            cell.CellEvent = config.CustomBorder;
            cell.Colspan = config.Colspan;
            cell.Rowspan = config.Rowspan;
            if (config.Padding > 0)
            {
                cell.Padding = config.Padding;
            }
            else {
                cell.PaddingLeft = config.PaddingLeft;
                cell.PaddingRight = config.PaddingRight;
                cell.PaddingTop = config.PaddingTop;
                cell.PaddingBottom = config.PaddingBottom;
            }
            table.AddCell(cell);

        }

    }

    public class PdfPCellConfig
    {
        public int Border { get; set; } = PdfPCell.NO_BORDER; // Valor por defecto
        public int VerticalAlignment { get; set; }
        public int HorizontalAlignment { get; set; }
        public CustomBorder CustomBorder { get; set; }
        public int Colspan { get; set; } = 1;
        public int Rowspan { get; set; } = 1;

        public float PaddingLeft { get; set; } = 0;
        public float PaddingRight { get; set; } = 0;
        public float PaddingTop { get; set; } = 0;
        public float PaddingBottom { get; set; } = 0;
        public float Padding { get; set; } = 0;
    }
}