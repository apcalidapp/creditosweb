using iTextSharp.text;
using iTextSharp.text.pdf;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class PageEventHelper : PdfPageEventHelper
    {
        PdfContentByte cb;
        PdfTemplate template;
        BaseFont bf = null;
        private PrevisionEECCEntity entity;


        public PageEventHelper(PrevisionEECCEntity entity)
        {
            // TODO: Complete member initialization
            this.entity = entity;
        }

        public override void OnOpenDocument(PdfWriter writer, Document document)
        {
            bf = BaseFont.CreateFont(BaseFont.HELVETICA, BaseFont.CP1252, BaseFont.NOT_EMBEDDED);
            cb = writer.DirectContent;
            template = cb.CreateTemplate(50, 50);
        }

        public override void OnStartPage(PdfWriter writer, Document document)
        {
            base.OnStartPage(writer, document); 

            LineDash solid = new SolidLine();
            solid.setLineaWidth(0.5f);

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
            string texto3 = "";
            string texto4 = "";


            //logo y fecha
            string thisApp = HttpContext.Current.Request.PhysicalApplicationPath.ToString();
            Image imgLogo = Image.GetInstance(thisApp + "/img/logodm.png");
            imgLogo.ScaleToFit(160, 25);

            float[] columnWidthsfecha = { 0.05f, 0.01f, 0.07f };
            PdfPTable tableFecha = new PdfPTable(columnWidthsfecha);
            tableFecha.WidthPercentage = 25f;
            tableFecha.DefaultCell.UseAscender = true;
            tableFecha.DefaultCell.UseDescender = true;
            tableFecha.SpacingBefore = 5;

            string anio = DateTime.Now.Year.ToString();
            string mes = DateTime.Now.Month.ToString();
            string dia = DateTime.Now.Day.ToString();
            string hora = DateTime.Now.ToString("HH:mm:ss");

            PdfPCell cell = new PdfPCell(new Phrase("Modulo", font_texto_9));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);                
            tableFecha.AddCell(cell);

            cell = new PdfPCell(new Phrase(":", font_texto_9));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            tableFecha.AddCell(cell);

            cell = new PdfPCell(new Phrase("Previsión Social", font_texto_9));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);                
            tableFecha.AddCell(cell);


            cell = new PdfPCell(new Phrase("Fecha", font_texto_9));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);                
            tableFecha.AddCell(cell);

            cell = new PdfPCell(new Phrase(":", font_texto_9));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            tableFecha.AddCell(cell);

            cell = new PdfPCell(new Phrase(dia + "/" + mes + "/" + anio, font_texto_9));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);                
            tableFecha.AddCell(cell);


            cell = new PdfPCell(new Phrase("Hora", font_texto_9));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);                
            tableFecha.AddCell(cell);

            cell = new PdfPCell(new Phrase(":", font_texto_9));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            tableFecha.AddCell(cell);

            cell = new PdfPCell(new Phrase(hora, font_texto_9));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);                
            tableFecha.AddCell(cell);

            cell = new PdfPCell(new Phrase("Página", font_texto_9));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);                
            tableFecha.AddCell(cell);

            cell = new PdfPCell(new Phrase(":", font_texto_9));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            tableFecha.AddCell(cell);

            cell = new PdfPCell(new Phrase("", font_texto_9));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);                
            tableFecha.AddCell(cell);

            float[] columnWidthsL = { 9, 3.5f };
            PdfPTable tableL = new PdfPTable(columnWidthsL);
            tableL.WidthPercentage = 98f;
            tableL.DefaultCell.UseAscender = true;
            tableL.DefaultCell.UseDescender = true;
            tableL.SpacingBefore = 10;

            cell = new PdfPCell();
            cell = new PdfPCell(imgLogo);
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            cell.FixedHeight = 20;
            tableL.AddCell(cell);

            cell = new PdfPCell();
            cell = new PdfPCell(tableFecha);
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_RIGHT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            tableL.AddCell(cell);

            document.Add(tableL);


            //titulo
            float[] columnWidthsT = { 10f };
            PdfPTable tableT = new PdfPTable(columnWidthsT);
            tableT.WidthPercentage = 80f;
            tableT.DefaultCell.UseAscender = true;
            tableT.DefaultCell.UseDescender = true;
            tableT.SpacingBefore = 5;            

            cell = new PdfPCell(new Phrase("ESTADO DE CUENTA INDIVIDUAL DE APORTES AL " + this.entity.FECCAL, font_titulo));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_CENTER;
            cell.VerticalAlignment = Element.ALIGN_CENTER;            
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            tableT.AddCell(cell);

            cell = new PdfPCell(new Phrase("(Monto en Soles)", font_texto_9));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_CENTER;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            tableT.AddCell(cell);

            document.Add(tableT);
                    

            //linea
            float[] columnWidthsLine = { 12f };
            PdfPTable tableLine = new PdfPTable(columnWidthsLine);
            tableLine.WidthPercentage = 98f;
            tableLine.DefaultCell.UseAscender = true;
            tableLine.DefaultCell.UseDescender = true;

            cell = new PdfPCell(new Phrase(" ", font_titulo));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_CENTER;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            cell.CellEvent = new CustomBorder(null, null, null, solid);
            cell.FixedHeight = 4;
            tableLine.AddCell(cell);


            document.Add(tableLine);


            //cabecera
            float[] columnWidthsCab = { 2, 0.1f, 1, 4.5f, 1.7f, 0.1f, 1 };
            PdfPTable tableCab = new PdfPTable(columnWidthsCab);
            tableCab.WidthPercentage = 98f;
            tableCab.DefaultCell.UseAscender = true;
            tableCab.DefaultCell.UseDescender = true;

            //fila1
            cell = new PdfPCell(new Phrase("DNI", font_texto_7_bold));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            tableCab.AddCell(cell);

            cell = new PdfPCell(new Phrase(":", font_texto_7));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            tableCab.AddCell(cell);

            cell = new PdfPCell(new Phrase(this.entity.ASODNI, font_texto_8));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            tableCab.AddCell(cell);

            cell = new PdfPCell(new Phrase(this.entity.ASOAPENOMDNI, font_texto_8));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            tableCab.AddCell(cell);

            cell = new PdfPCell(new Phrase("REG. PENSIÓN", font_texto_7_bold));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            tableCab.AddCell(cell);

            cell = new PdfPCell(new Phrase(":", font_texto_7));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            tableCab.AddCell(cell);

            cell = new PdfPCell(new Phrase(this.entity.REGPENDES, font_texto_8));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            tableCab.AddCell(cell);


            //fila2
            cell = new PdfPCell(new Phrase("UGEL", font_texto_7_bold));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            tableCab.AddCell(cell);

            cell = new PdfPCell(new Phrase(":", font_texto_7));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            tableCab.AddCell(cell);

            cell = new PdfPCell(new Phrase(entity.USENOM, font_texto_8));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            cell.Colspan = 2;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            tableCab.AddCell(cell);

            //cell = new PdfPCell(new Phrase(" ", font_texto_7));
            //cell.Border = PdfPCell.NO_BORDER;
            //cell.HorizontalAlignment = Element.ALIGN_LEFT;
            //cell.VerticalAlignment = Element.ALIGN_CENTER;
            ////cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            //tableCab.AddCell(cell);

            cell = new PdfPCell(new Phrase("FECHA DE CALCULO", font_texto_7_bold));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            tableCab.AddCell(cell);

            cell = new PdfPCell(new Phrase(":", font_texto_7));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            tableCab.AddCell(cell);

            cell = new PdfPCell(new Phrase(entity.FECCAL, font_texto_8));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            tableCab.AddCell(cell);

            //fila3
            cell = new PdfPCell(new Phrase("NOMBRAMIENTO", font_texto_7_bold));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            tableCab.AddCell(cell);

            cell = new PdfPCell(new Phrase(":", font_texto_7));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            tableCab.AddCell(cell);

            cell = new PdfPCell(new Phrase(entity.ASOFRESNOM, font_texto_8));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            tableCab.AddCell(cell);

            cell = new PdfPCell(new Phrase("N° " + entity.ASORESNOM, font_texto_8));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            tableCab.AddCell(cell);


            if (!entity.TIPCUEIND.Equals("3"))
            {
                cell = new PdfPCell(new Phrase("FECHA DE CESE", font_texto_7_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tableCab.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto_7));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tableCab.AddCell(cell);

                cell = new PdfPCell(new Phrase(entity.ASOFRESCESE, font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tableCab.AddCell(cell);
            }
            else
            {
                cell = new PdfPCell(new Phrase(" ", font_texto_7));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tableCab.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", font_texto_7));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tableCab.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", font_texto_7));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tableCab.AddCell(cell);
            }

            //fila4
            cell = new PdfPCell(new Phrase("AÑOS DE NOMBRAMIENTO", font_texto_7_bold));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            tableCab.AddCell(cell);

            cell = new PdfPCell(new Phrase(":", font_texto_7));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            tableCab.AddCell(cell);

            cell = new PdfPCell(new Phrase(entity.ANIOSNOM + " AÑOS", font_texto_8));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            tableCab.AddCell(cell);

            cell = new PdfPCell(new Phrase(" ", font_texto_7));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            tableCab.AddCell(cell);

            cell = new PdfPCell(new Phrase("ÚLTIMO APORTE", font_texto_7_bold));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            tableCab.AddCell(cell);

            cell = new PdfPCell(new Phrase(":", font_texto_7));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            tableCab.AddCell(cell);

            cell = new PdfPCell(new Phrase(getFormatoFecha(this.entity.ANOMESULTAPO), font_texto_8));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            tableCab.AddCell(cell);

            //fila5
            cell = new PdfPCell(new Phrase("CARTA DE AUT. DSCTO.", font_texto_7_bold));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            tableCab.AddCell(cell);

            cell = new PdfPCell(new Phrase(":", font_texto_7));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            tableCab.AddCell(cell);

            cell = new PdfPCell(new Phrase(entity.FECAUTDESAPO, font_texto_8));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            cell.Colspan = 5;
            //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            tableCab.AddCell(cell);

            document.Add(tableCab);


            //detalle
            float[] columnWidthsDet = { 2, 3, 1, 1, 1, 1, 1.3f, 1 };
            PdfPTable tableDet = new PdfPTable(columnWidthsDet);
            tableDet.WidthPercentage = 98f;
            tableDet.DefaultCell.UseAscender = true;
            tableDet.DefaultCell.UseDescender = true;
            tableDet.SpacingBefore = 1;

            //fila1
            cell = new PdfPCell(new Phrase("PERIODO", font_texto_bold_9));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            cell.CellEvent = new CustomBorder(solid, null, solid, null);
            tableDet.AddCell(cell);

            cell = new PdfPCell(new Phrase("DESCRIPCIÓN DE UGEL", font_texto_bold_9));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            cell.CellEvent = new CustomBorder(null, null, solid, null);
            tableDet.AddCell(cell);

            cell = new PdfPCell(new Phrase("CAPITAL ACUMU.", font_texto_bold_9));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            cell.CellEvent = new CustomBorder(null, null, solid, null);
            tableDet.AddCell(cell);

            cell = new PdfPCell(new Phrase("INTERES", font_texto_bold_9));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            cell.CellEvent = new CustomBorder(null, null, solid, null);
            tableDet.AddCell(cell);

            cell = new PdfPCell(new Phrase("BONUS", font_texto_bold_9));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            cell.CellEvent = new CustomBorder(null, null, solid, null);
            tableDet.AddCell(cell);

            cell = new PdfPCell(new Phrase("APORTE", font_texto_bold_9));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            cell.CellEvent = new CustomBorder(null, null, solid, null);
            tableDet.AddCell(cell);

            cell = new PdfPCell(new Phrase("DEV. APORTES", font_texto_bold_9));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            cell.CellEvent = new CustomBorder(null, null, solid, null);
            tableDet.AddCell(cell);

            cell = new PdfPCell(new Phrase("TOTAL ACUM.", font_texto_bold_9));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            cell.CellEvent = new CustomBorder(null, solid, solid, null);
            tableDet.AddCell(cell);

            cell = new PdfPCell(new Phrase(" ", font_texto_bold_9));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            cell.CellEvent = new CustomBorder(solid, solid, null, solid);
            cell.Colspan = 8;
            tableDet.AddCell(cell);

            document.Add(tableDet);
        }

        public override void OnEndPage(PdfWriter writer, Document doc)
        {

            base.OnEndPage(writer, doc);
            int pageN = writer.PageNumber;
            String text = "" + pageN + " de ";
            float len = bf.GetWidthPoint(text, 8);
            Rectangle pageSize = doc.PageSize;
            cb.BeginText();
            cb.SetFontAndSize(bf, 8);
            cb.SetTextMatrix(pageSize.GetLeft(477), pageSize.GetBottom(766));
            cb.ShowText(text);
            cb.EndText();

            cb.AddTemplate(template, pageSize.GetLeft(477) + len, pageSize.GetBottom(766));
            cb.BeginText();
            cb.SetFontAndSize(bf, 8);
            //cb.ShowTextAligned(PdfContentByte.ALIGN_RIGHT,
            //    "Printed On ",
            //    pageSize.GetRight(40),
            //    pageSize.GetBottom(30), 0);
            cb.EndText();
        }


        public override void OnCloseDocument(PdfWriter writer, Document document)
        {
            base.OnCloseDocument(writer, document);
            template.BeginText();
            template.SetFontAndSize(bf, 8);
            template.SetTextMatrix(0, 0);
            template.ShowText("" + (writer.PageNumber));
            template.EndText();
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