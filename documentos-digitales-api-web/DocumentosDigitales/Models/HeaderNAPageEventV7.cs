using iTextSharp.text.pdf;
using iTextSharp.text;
using System.Web;
using System;
using System.Collections.Generic;
using iTextSharp.text.pdf.draw;

namespace DocumentosDigitales.Models
{
    public class HeaderNAPageEventV7 : PdfPageEventHelper
    {
        Font font = FontFactory.GetFont("Helvetica", 8F, Font.NORMAL);
        Font font_bold = FontFactory.GetFont("Helvetica", 8F, Font.BOLD);
        Font font_titulo = FontFactory.GetFont("Helvetica", 11F, Font.BOLD);
        Font font_texto = FontFactory.GetFont("Helvetica", 8F, Font.NORMAL);
        Font font_texto_bold = FontFactory.GetFont("Helvetica", 8F, Font.BOLD);
        LineSeparator linea = new LineSeparator(1f, 100f, BaseColor.BLACK, 1, 1);
        LineDash solid = new SolidLine();
        PdfTemplate template;
        Image total;

        private PreCabecera cabecera;
        private Boolean esOrientacionHorizontal;
        private CuentaIndividualData data;

        public HeaderNAPageEventV7(PreCabecera cabecera, CuentaIndividualData data, bool esOrientacionHorizontal = false)
        {
            this.cabecera = cabecera;
            this.esOrientacionHorizontal = esOrientacionHorizontal;
            this.data = data;
        }

        public override void OnOpenDocument(PdfWriter writer, Document document)
        {
            template = writer.DirectContent.CreateTemplate(30, 16);
            try
            {
                total = Image.GetInstance(template);
            }
            catch (DocumentException de)
            {
                throw de;
            }
        }

        public override void OnStartPage(PdfWriter writer, Document document)
        {
            solid.setColor(0, 0, 0);
            solid.setLineaWidth(0.7f);
            string fechaActual = cabecera.FECHA;
            string horaActual = cabecera.HORA;
            
            PdfPTable table;

            if (esOrientacionHorizontal)
            {
                table = new PdfPTable(new float[] { 0.8f, 0.1f, 0.1f });
            }
            else {
                table = new PdfPTable(new float[] { 0.8f, 0.08f, 0.12f });
            }

            table.WidthPercentage = 100f;
            table.DefaultCell.UseAscender = true;
            table.DefaultCell.UseDescender = true;

            string thisApp = HttpContext.Current.Request.PhysicalApplicationPath.ToString();
            Image img = Image.GetInstance(thisApp + "/img/logodmdocumento.png");
            img.ScaleToFit(200, 33);

            PdfPCell cell = new PdfPCell(img);
            cell.Border = PdfPCell.NO_BORDER;
            cell.Rowspan = 3;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            table.AddCell(cell);

            cell = new PdfPCell(new Phrase("Fecha ", font));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_BOTTOM;
            table.AddCell(cell);

            cell = new PdfPCell(new Phrase(": " + fechaActual, font));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_BOTTOM;
            table.AddCell(cell);

            cell = new PdfPCell(new Phrase("Hora", font));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
            table.AddCell(cell);

            cell = new PdfPCell(new Phrase(": " + horaActual, font));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
            table.AddCell(cell);

            cell = new PdfPCell(new Phrase("Página", font));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
            table.AddCell(cell);

            cell = new PdfPCell(new Phrase(": " + writer.PageNumber.ToString(), font));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
            table.AddCell(cell);

            document.Add(table);


            /************************TITULO*********************************/
            document.Add(new Paragraph("Módulo de Previsión", font_texto));
            Paragraph p = new Paragraph("ESTADO DE CUENTA INDIVIDUAL DE APORTES AL "
                + data.CABECERA[0].FECCAL + "\n(Monto en Soles)", font_titulo);
            p.Alignment = Element.ALIGN_CENTER;
            p.SpacingAfter = 15;
            document.Add(p);

            /***************************** CABECERA ****************************/

            PdfPTable tableCabecera = new PdfPTable(new float[] { 0.2f, 0.1f, 0.03f, 0.26f, 0.2f, 0.1f, 0.03f, 0.08f });
            tableCabecera.WidthPercentage = 100f;
            tableCabecera.DefaultCell.UseAscender = true;
            tableCabecera.DefaultCell.UseDescender = true;
            tableCabecera.SpacingAfter = 10;


            addCellText("DNI", font_texto_bold, tableCabecera, new PdfPCellConfig
            {
                HorizontalAlignment = Element.ALIGN_LEFT,
                VerticalAlignment = Element.ALIGN_CENTER,
                PaddingTop = 3,
                CustomBorder = new CustomBorder(null, null, solid, null)
            });
            addCellText(": " + data.CABECERA[0].ASODNI + "  " + data.CABECERA[0].ASOAPENOMDNI, font_texto, tableCabecera, new PdfPCellConfig
            {
                HorizontalAlignment = Element.ALIGN_LEFT,
                VerticalAlignment = Element.ALIGN_CENTER,
                Colspan = 3,
                PaddingTop = 3,
                CustomBorder = new CustomBorder(null, null, solid, null)
            });
            addCellText("REG. PENSIÓN", font_texto_bold, tableCabecera, new PdfPCellConfig
            {
                HorizontalAlignment = Element.ALIGN_LEFT,
                VerticalAlignment = Element.ALIGN_CENTER,
                PaddingTop = 3,
                CustomBorder = new CustomBorder(null, null, solid, null)
            });
            addCellText(": " + data.CABECERA[0].REGPENABR, font_texto, tableCabecera, new PdfPCellConfig
            {
                HorizontalAlignment = Element.ALIGN_LEFT,
                VerticalAlignment = Element.ALIGN_CENTER,
                Colspan = 3,
                PaddingTop = 3,
                CustomBorder = new CustomBorder(null, null, solid, null)
            });

            addCellText("UGEL", font_texto_bold, tableCabecera, new PdfPCellConfig
            {
                HorizontalAlignment = Element.ALIGN_LEFT,
                VerticalAlignment = Element.ALIGN_CENTER,
            });
            addCellText(": " + data.CABECERA[0].UGEL, font_texto, tableCabecera, new PdfPCellConfig
            {
                HorizontalAlignment = Element.ALIGN_LEFT,
                VerticalAlignment = Element.ALIGN_CENTER,
                Colspan = 3,
            });
            addCellText("FECHA DE CÁLCULO", font_texto_bold, tableCabecera, new PdfPCellConfig
            {
                HorizontalAlignment = Element.ALIGN_LEFT,
                VerticalAlignment = Element.ALIGN_CENTER,
            });
            addCellText(": " + data.CABECERA[0].FECCAL, font_texto, tableCabecera, new PdfPCellConfig
            {
                HorizontalAlignment = Element.ALIGN_LEFT,
                VerticalAlignment = Element.ALIGN_CENTER,
                Colspan = 3,
            });

            addCellText("NOMBRAMIENTO", font_texto_bold, tableCabecera, new PdfPCellConfig
            {
                HorizontalAlignment = Element.ALIGN_LEFT,
                VerticalAlignment = Element.ALIGN_CENTER,
            });
            addCellText(": " + data.CABECERA[0].ASOFRESNOM, font_texto, tableCabecera, new PdfPCellConfig
            {
                HorizontalAlignment = Element.ALIGN_LEFT,
                VerticalAlignment = Element.ALIGN_CENTER,
            });
            addCellText("N°", font_texto_bold, tableCabecera, new PdfPCellConfig
            {
                HorizontalAlignment = Element.ALIGN_LEFT,
                VerticalAlignment = Element.ALIGN_CENTER,
            });
            addCellText(data.CABECERA[0].ASORESNOM, font_texto, tableCabecera, new PdfPCellConfig
            {
                HorizontalAlignment = Element.ALIGN_LEFT,
                VerticalAlignment = Element.ALIGN_CENTER,
            });

            if (data.CABECERA[0].ASOFRESCESE != null)
            {
                addCellText("FECHA DE CESE", font_texto_bold, tableCabecera, new PdfPCellConfig
                {
                    HorizontalAlignment = Element.ALIGN_LEFT,
                    VerticalAlignment = Element.ALIGN_CENTER,
                });
                addCellText(": " + data.CABECERA[0].ASOFRESCESE, font_texto, tableCabecera, new PdfPCellConfig
                {
                    HorizontalAlignment = Element.ALIGN_LEFT,
                    VerticalAlignment = Element.ALIGN_CENTER,

                });
                addCellText("N°", font_texto_bold, tableCabecera, new PdfPCellConfig
                {
                    HorizontalAlignment = Element.ALIGN_LEFT,
                    VerticalAlignment = Element.ALIGN_CENTER,
                });
                addCellText(data.CABECERA[0].ASORESCESE, font_texto, tableCabecera, new PdfPCellConfig
                {
                    HorizontalAlignment = Element.ALIGN_LEFT,
                    VerticalAlignment = Element.ALIGN_CENTER,
                });
            }
            else
            {
                addCellText(" ", font_texto_bold, tableCabecera, new PdfPCellConfig
                {
                    HorizontalAlignment = Element.ALIGN_LEFT,
                    VerticalAlignment = Element.ALIGN_CENTER,
                    Colspan = 4
                });
            }

            addCellText("AÑOS DE NOMBRAMIENTO", font_texto_bold, tableCabecera, new PdfPCellConfig
            {
                HorizontalAlignment = Element.ALIGN_LEFT,
                VerticalAlignment = Element.ALIGN_CENTER,
            });
            addCellText(": " + data.CABECERA[0].ANIO_NOMBRAMIENTO, font_texto, tableCabecera, new PdfPCellConfig
            {
                HorizontalAlignment = Element.ALIGN_LEFT,
                VerticalAlignment = Element.ALIGN_CENTER,
                Colspan = 3,
            });
            addCellText("ÚLTIMO APORTE", font_texto_bold, tableCabecera, new PdfPCellConfig
            {
                HorizontalAlignment = Element.ALIGN_LEFT,
                VerticalAlignment = Element.ALIGN_CENTER,
            });
            addCellText(": " + data.CABECERA[0].ULTIMO_APORTE, font_texto, tableCabecera, new PdfPCellConfig
            {
                HorizontalAlignment = Element.ALIGN_LEFT,
                VerticalAlignment = Element.ALIGN_CENTER,
                Colspan = 3,
            });

            addCellText("CARTA DE AUT. DE DSCTO.", font_texto_bold, tableCabecera, new PdfPCellConfig
            {
                HorizontalAlignment = Element.ALIGN_LEFT,
                VerticalAlignment = Element.ALIGN_CENTER,
                PaddingBottom = 3,
                CustomBorder = new CustomBorder(null, null, null, solid)
            });
            addCellText(": " + data.CABECERA[0].CARTA_AUTORIZACION, font_texto, tableCabecera, new PdfPCellConfig
            {
                HorizontalAlignment = Element.ALIGN_LEFT,
                VerticalAlignment = Element.ALIGN_CENTER,
                Colspan = 7,
                PaddingBottom = 3,
                CustomBorder = new CustomBorder(null, null, null, solid)
            });
            document.Add(tableCabecera);

        }
        public override void OnEndPage(PdfWriter writer, Document document)
        {
            
        }

        public override void OnCloseDocument(PdfWriter writer, Document document)
        {
            ColumnText.ShowTextAligned(template, Element.ALIGN_CENTER, new Phrase("" + writer.PageNumber, font), 4, 4, 0);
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

    }
}