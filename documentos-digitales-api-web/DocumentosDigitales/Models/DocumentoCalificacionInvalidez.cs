using iTextSharp.text.pdf;
using iTextSharp.text;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.IO;

namespace DocumentosDigitales.Models
{
    public class DocumentoCalificacionInvalidez
    {
        readonly log4net.ILog log = log4net.LogManager.GetLogger(
            System.Reflection.MethodBase.GetCurrentMethod().DeclaringType
        );

        public MemoryStream CrearDocumentoCalificacionInvalidez(SolicitudBeneEntity entity1, CalificacionBeneEntity entity2, IndicadoresBeneEntity entity3)
        {
            MemoryStream arrayOutputStream_o = new MemoryStream();
            Document document = new Document(PageSize.A4);

            string[] valores = entity2.VALORES.Split(',');

            //16:True,17:True,18:True,19:True,20:True,21:True,22:True,23:True,24:True,25:,31:NINGUNNA


            string Valor16 = valores[0];
            string Valor17 = valores[1];
            string Valor18 = valores[2];
            string Valor19 = valores[3];
            string Valor20 = valores[4];
            string Valor21 = valores[5];
            string Valor22 = valores[6];
            string Valor24 = valores[7];
            string Valor25 = valores[9];
            string Valor31 = valores[9];

            string[] _valor31 = Valor31.Split(':');
            string _valor31Valor = _valor31[1];

            try
            {
                LineDash solid = new SolidLine();
                solid.setLineaWidth(0.5f);

                LineDash solid_marco = new SolidLine();
                solid_marco.setLineaWidth(8);
                solid_marco.setColor(11, 121, 197);

                document.SetMargins(40, 40, 20, 20);
                PdfWriter writer = PdfWriter.GetInstance(document, arrayOutputStream_o);
                document.Open();

                int R = 11;
                int G = 121;
                int B = 197;

                Font font_titulo = FontFactory.GetFont(BaseFont.HELVETICA, 12F, Font.BOLD);
                Font font_texto = FontFactory.GetFont(BaseFont.HELVETICA, 11F, Font.NORMAL);
                Font font_texto_bold = FontFactory.GetFont(BaseFont.HELVETICA, 11F, Font.BOLD);
                Font font_texto_bold_9 = FontFactory.GetFont(BaseFont.HELVETICA, 9F, Font.BOLD);
                Font font_texto_9 = FontFactory.GetFont(BaseFont.HELVETICA, 9F, Font.NORMAL);
                Font font_texto_bold_8 = FontFactory.GetFont(BaseFont.HELVETICA, 8, Font.BOLD);
                Font font_texto_8 = FontFactory.GetFont(BaseFont.HELVETICA, 8F, Font.NORMAL);
                Font font_texto_9_white = FontFactory.GetFont(BaseFont.HELVETICA, 9F, BaseColor.WHITE);
                Font font_texto_10 = FontFactory.GetFont(BaseFont.HELVETICA, 10F, Font.NORMAL);
                Font font_small_bold = FontFactory.GetFont(BaseFont.HELVETICA, 5, Font.BOLD);

                //logo
                string thisApp = HttpContext.Current.Request.PhysicalApplicationPath.ToString();
                Image imgLogo = Image.GetInstance(thisApp + "/img/logodm.png");
                imgLogo.ScaleToFit(160, 22);

                Image imgCheck = Image.GetInstance(thisApp + "/img/success.png");
                imgCheck.ScaleToFit(100, 18);


                float[] columnWidthsL = { 1 };
                PdfPTable tabla_cabecera = new PdfPTable(columnWidthsL);
                tabla_cabecera.WidthPercentage = 100;
                tabla_cabecera.DefaultCell.UseAscender = true;
                tabla_cabecera.DefaultCell.UseDescender = true;
                tabla_cabecera.SpacingBefore = 10;

                PdfPCell cell_cabecera = new PdfPCell(imgLogo);
                cell_cabecera.Border = PdfPCell.NO_BORDER;
                cell_cabecera.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_cabecera.VerticalAlignment = Element.ALIGN_CENTER;
                cell_cabecera.FixedHeight = 20;
                tabla_cabecera.AddCell(cell_cabecera);

                string tipo = "POR INVALIDEZ";

                cell_cabecera = new PdfPCell(new Phrase("HOJA DE CALIFICACIÓN DE SOLICITUD " + tipo, font_titulo));
                cell_cabecera.Border = PdfPCell.NO_BORDER;
                cell_cabecera.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_cabecera.VerticalAlignment = Element.ALIGN_CENTER;
                cell_cabecera.PaddingTop = 20;
                cell_cabecera.PaddingBottom = 30;
                tabla_cabecera.AddCell(cell_cabecera);

                Paragraph parrafo = new Paragraph("DOCENTE: ", font_texto_bold);
                parrafo.Add(new Chunk(entity1.NOMAPE, font_texto));

                cell_cabecera = new PdfPCell(new Phrase(parrafo));
                cell_cabecera.Border = PdfPCell.NO_BORDER;
                cell_cabecera.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_cabecera.VerticalAlignment = Element.ALIGN_LEFT;
                cell_cabecera.PaddingTop = 10;
                tabla_cabecera.AddCell(cell_cabecera);

                parrafo = new Paragraph("DNI: ", font_texto_bold);
                parrafo.Add(new Chunk(entity1.ASODNI, font_texto));
                cell_cabecera = new PdfPCell(new Phrase(parrafo));
                cell_cabecera.Border = PdfPCell.NO_BORDER;
                cell_cabecera.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_cabecera.VerticalAlignment = Element.ALIGN_LEFT;
                cell_cabecera.PaddingTop = 10;
                tabla_cabecera.AddCell(cell_cabecera);

                parrafo = new Paragraph("USUARIO Y OFICINA QUE RECIBE LA SOLICITUD Y DOCUMENTOS: ", font_texto_bold);
                parrafo.Add(new Chunk(entity1.ASESOR, font_texto));
                cell_cabecera = new PdfPCell(new Phrase(parrafo));
                cell_cabecera.Border = PdfPCell.NO_BORDER;
                cell_cabecera.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_cabecera.VerticalAlignment = Element.ALIGN_LEFT;
                cell_cabecera.PaddingTop = 10;
                tabla_cabecera.AddCell(cell_cabecera);

                parrafo = new Paragraph("FECHA DE SOLICITUD: ", font_texto_bold);
                parrafo.Add(new Chunk(entity1.FECREG, font_texto));
                cell_cabecera = new PdfPCell(new Phrase(parrafo));
                cell_cabecera.Border = PdfPCell.NO_BORDER;
                cell_cabecera.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_cabecera.VerticalAlignment = Element.ALIGN_LEFT;
                cell_cabecera.PaddingTop = 10;
                tabla_cabecera.AddCell(cell_cabecera);

                float[] columns = { 1 };
                PdfPTable tabla_general = new PdfPTable(columns);
                tabla_general.WidthPercentage = 100;
                tabla_general.DefaultCell.UseAscender = true;
                tabla_general.DefaultCell.UseDescender = true;

                PdfPCell cell_general = new PdfPCell();
                cell_general = new PdfPCell(tabla_cabecera);
                cell_general.Border = PdfPCell.NO_BORDER;
                cell_general.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_general.VerticalAlignment = Element.ALIGN_CENTER;
                //cell_general.CellEvent = new CustomBorder(solid_marco, solid_marco, solid_marco, solid_marco);
                //cell_general.FixedHeight = document.PageSize.Height - document.TopMargin - document.BottomMargin;
                cell_general.PaddingBottom = 10;
                cell_general.PaddingTop = 10;
                cell_general.PaddingLeft = 20;
                cell_general.PaddingRight = 20;
                tabla_general.AddCell(cell_general);

                //document.Add(tabla_general);

                //Crear Tabla de 4 Columnas
                float[] columns_detale = { 0.2f, 1, 1, 1, 0.2f };
                PdfPTable tabla_detalle = new PdfPTable(columns_detale);
                tabla_detalle.WidthPercentage = 100;
                tabla_detalle.DefaultCell.UseAscender = true;
                tabla_detalle.DefaultCell.UseDescender = true;
                tabla_detalle.SpacingBefore = 10;

                PdfPCell cell_detaltalle = new PdfPCell(new Phrase("", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                cell_detaltalle.Colspan = 5;
                tabla_detalle.AddCell(cell_detaltalle);

                //Aqui va lo comentado

                //ini Fila 01
                cell_detaltalle = new PdfPCell(new Phrase("1", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                tabla_detalle.AddCell(cell_detaltalle);

                cell_detaltalle = new PdfPCell(new Phrase("Resolución de cese " + tipo.ToLower() + " (copia autenticada)", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                cell_detaltalle.Colspan = 3;
                tabla_detalle.AddCell(cell_detaltalle);

                switch (Valor16.Contains("True"))
                {
                    case true: cell_detaltalle = new PdfPCell(imgCheck); break;
                    case false: cell_detaltalle = new PdfPCell(new Phrase("", font_texto_9)); break;
                }
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                cell_detaltalle.FixedHeight = 20;
                tabla_detalle.AddCell(cell_detaltalle);

                //ini Fila 02
                cell_detaltalle = new PdfPCell(new Phrase("2", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                tabla_detalle.AddCell(cell_detaltalle);

                cell_detaltalle = new PdfPCell(new Phrase("Dictamen médico de incapacidad (copia auntenticada)", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                cell_detaltalle.Colspan = 2;
                tabla_detalle.AddCell(cell_detaltalle);

                cell_detaltalle = new PdfPCell(new Phrase("", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                tabla_detalle.AddCell(cell_detaltalle);

                switch (Valor17.Contains("True"))
                {
                    case true: cell_detaltalle = new PdfPCell(imgCheck); break;
                    case false: cell_detaltalle = new PdfPCell(new Phrase("", font_texto_9)); break;
                }
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                cell_detaltalle.FixedHeight = 20;
                tabla_detalle.AddCell(cell_detaltalle);

                //ini Fila 03
                cell_detaltalle = new PdfPCell(new Phrase("3", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                tabla_detalle.AddCell(cell_detaltalle);

                cell_detaltalle = new PdfPCell(new Phrase("DNI vigente", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                cell_detaltalle.Colspan = 2;
                tabla_detalle.AddCell(cell_detaltalle);

                cell_detaltalle = new PdfPCell(new Phrase("", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                tabla_detalle.AddCell(cell_detaltalle);

                switch (Valor18.Contains("True"))
                {
                    case true: cell_detaltalle = new PdfPCell(imgCheck); break;
                    case false: cell_detaltalle = new PdfPCell(new Phrase("", font_texto_9)); break;
                }
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                cell_detaltalle.FixedHeight = 20;
                tabla_detalle.AddCell(cell_detaltalle);

                //ini Fila 04
                cell_detaltalle = new PdfPCell(new Phrase("4", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                tabla_detalle.AddCell(cell_detaltalle);

                cell_detaltalle = new PdfPCell(new Phrase("Verificación de Comafp, Essalud o DJ", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                cell_detaltalle.Colspan = 2;
                tabla_detalle.AddCell(cell_detaltalle);

                cell_detaltalle = new PdfPCell(new Phrase(entity3.PERULTAPO, font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                tabla_detalle.AddCell(cell_detaltalle);

                switch (Valor19.Contains("True"))
                {
                    case true: cell_detaltalle = new PdfPCell(imgCheck); break;
                    case false: cell_detaltalle = new PdfPCell(new Phrase("", font_texto_9)); break;
                }
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                cell_detaltalle.FixedHeight = 20;
                tabla_detalle.AddCell(cell_detaltalle);

                //ini Fila 04
                cell_detaltalle = new PdfPCell(new Phrase("5", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                tabla_detalle.AddCell(cell_detaltalle);

                cell_detaltalle = new PdfPCell(new Phrase("Periodo de última aportación (MMA)", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                cell_detaltalle.Colspan = 2;
                tabla_detalle.AddCell(cell_detaltalle);

                cell_detaltalle = new PdfPCell(new Phrase(entity3.PERULTAPO, font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                tabla_detalle.AddCell(cell_detaltalle);

                switch (Valor20.Contains("True"))
                {
                    case true: cell_detaltalle = new PdfPCell(imgCheck); break;
                    case false: cell_detaltalle = new PdfPCell(new Phrase("", font_texto_9)); break;
                }
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                cell_detaltalle.FixedHeight = 20;
                tabla_detalle.AddCell(cell_detaltalle);

                //ini Fila 05
                cell_detaltalle = new PdfPCell(new Phrase("5", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                tabla_detalle.AddCell(cell_detaltalle);

                cell_detaltalle = new PdfPCell(new Phrase("Crédito vigente (MMA)", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                cell_detaltalle.Colspan = 2;
                tabla_detalle.AddCell(cell_detaltalle);

                cell_detaltalle = new PdfPCell(new Phrase(entity3.CREDITO_VIGENTE, font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                tabla_detalle.AddCell(cell_detaltalle);

                switch (Valor21.Contains("True"))
                {
                    case true: cell_detaltalle = new PdfPCell(imgCheck); break;
                    case false: cell_detaltalle = new PdfPCell(new Phrase("", font_texto_9)); break;
                }
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                cell_detaltalle.FixedHeight = 20;
                tabla_detalle.AddCell(cell_detaltalle);

                //ini Fila 06
                cell_detaltalle = new PdfPCell(new Phrase("6", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                tabla_detalle.AddCell(cell_detaltalle);

                cell_detaltalle = new PdfPCell(new Phrase("Saldo en el FSC (MMA)", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                cell_detaltalle.Colspan = 2;
                tabla_detalle.AddCell(cell_detaltalle);

                cell_detaltalle = new PdfPCell(new Phrase(entity3.SALDO_FSC, font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                tabla_detalle.AddCell(cell_detaltalle);

                switch (Valor22.Contains("True"))
                {
                    case true: cell_detaltalle = new PdfPCell(imgCheck); break;
                    case false: cell_detaltalle = new PdfPCell(new Phrase("", font_texto_9)); break;
                }
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                cell_detaltalle.FixedHeight = 20;
                tabla_detalle.AddCell(cell_detaltalle);

                //ini Fila 07
                cell_detaltalle = new PdfPCell(new Phrase("7", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                tabla_detalle.AddCell(cell_detaltalle);

                cell_detaltalle = new PdfPCell(new Phrase("Beneficio a otorgar", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                cell_detaltalle.Colspan = 2;
                tabla_detalle.AddCell(cell_detaltalle);

                cell_detaltalle = new PdfPCell(new Phrase("", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                tabla_detalle.AddCell(cell_detaltalle);

                cell_detaltalle = new PdfPCell(new Phrase("", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                tabla_detalle.AddCell(cell_detaltalle);

                //ini Fila 08
                cell_detaltalle = new PdfPCell(new Phrase("", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                tabla_detalle.AddCell(cell_detaltalle);

                cell_detaltalle = new PdfPCell(new Phrase("", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                cell_detaltalle.Colspan = 2;
                tabla_detalle.AddCell(cell_detaltalle);

                cell_detaltalle = new PdfPCell(new Phrase("Asociado", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                tabla_detalle.AddCell(cell_detaltalle);

                switch (Valor24.Contains("True"))
                {
                    case true: cell_detaltalle = new PdfPCell(imgCheck); break;
                    case false: cell_detaltalle = new PdfPCell(new Phrase("", font_texto_9)); break;
                }
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                cell_detaltalle.FixedHeight = 20;
                tabla_detalle.AddCell(cell_detaltalle);

                //ini Fila 09
                cell_detaltalle = new PdfPCell(new Phrase("", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                tabla_detalle.AddCell(cell_detaltalle);

                cell_detaltalle = new PdfPCell(new Phrase("", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                cell_detaltalle.Colspan = 2;
                tabla_detalle.AddCell(cell_detaltalle);

                cell_detaltalle = new PdfPCell(new Phrase("Beneficiario", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                tabla_detalle.AddCell(cell_detaltalle);

                switch (Valor25.Contains("True"))
                {
                    case true: cell_detaltalle = new PdfPCell(imgCheck); break;
                    case false: cell_detaltalle = new PdfPCell(new Phrase("", font_texto_9)); break;
                }
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                cell_detaltalle.FixedHeight = 20;
                tabla_detalle.AddCell(cell_detaltalle);

                //ini Fila 10
                cell_detaltalle = new PdfPCell(new Phrase("8", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                tabla_detalle.AddCell(cell_detaltalle);

                cell_detaltalle = new PdfPCell(new Phrase("Modalidad de pago", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                cell_detaltalle.Colspan = 2;
                tabla_detalle.AddCell(cell_detaltalle);

                cell_detaltalle = new PdfPCell(new Phrase("", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                tabla_detalle.AddCell(cell_detaltalle);

                cell_detaltalle = new PdfPCell(new Phrase("", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                tabla_detalle.AddCell(cell_detaltalle);

                //ini Fila 11
                cell_detaltalle = new PdfPCell(new Phrase("", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                tabla_detalle.AddCell(cell_detaltalle);

                cell_detaltalle = new PdfPCell(new Phrase("", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                cell_detaltalle.Colspan = 2;
                tabla_detalle.AddCell(cell_detaltalle);

                cell_detaltalle = new PdfPCell(new Phrase("Orden de pago en BCP", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                tabla_detalle.AddCell(cell_detaltalle);

                switch (entity1.TIPDESEID == 16)
                {
                    case true: cell_detaltalle = new PdfPCell(imgCheck); break;
                    case false: cell_detaltalle = new PdfPCell(new Phrase("", font_texto_9)); break;
                }
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                cell_detaltalle.FixedHeight = 20;
                tabla_detalle.AddCell(cell_detaltalle);

                //ini Fila 12
                cell_detaltalle = new PdfPCell(new Phrase("", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                tabla_detalle.AddCell(cell_detaltalle);

                cell_detaltalle = new PdfPCell(new Phrase("", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                cell_detaltalle.Colspan = 2;
                tabla_detalle.AddCell(cell_detaltalle);

                cell_detaltalle = new PdfPCell(new Phrase("Trans. Interbancaría a cta. del BN", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                tabla_detalle.AddCell(cell_detaltalle);

                switch (entity1.TIPDESEID == 20)
                {
                    case true: cell_detaltalle = new PdfPCell(imgCheck); break;
                    case false: cell_detaltalle = new PdfPCell(new Phrase("", font_texto_9)); break;
                }
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                cell_detaltalle.FixedHeight = 20;
                tabla_detalle.AddCell(cell_detaltalle);

                //ini Fila 13
                cell_detaltalle = new PdfPCell(new Phrase("", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                tabla_detalle.AddCell(cell_detaltalle);

                cell_detaltalle = new PdfPCell(new Phrase("", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                cell_detaltalle.Colspan = 2;
                tabla_detalle.AddCell(cell_detaltalle);

                cell_detaltalle = new PdfPCell(new Phrase("Depósito a cta. BCP", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                tabla_detalle.AddCell(cell_detaltalle);

                switch (entity1.TIPDESEID == 22)
                {
                    case true: cell_detaltalle = new PdfPCell(imgCheck); break;
                    case false: cell_detaltalle = new PdfPCell(new Phrase("", font_texto_9)); break;
                }
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                cell_detaltalle.FixedHeight = 20;
                tabla_detalle.AddCell(cell_detaltalle);

                //ini Fila 14
                cell_detaltalle = new PdfPCell(new Phrase("9", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                tabla_detalle.AddCell(cell_detaltalle);

                cell_detaltalle = new PdfPCell(new Phrase("Adjunta voucher con nombres completos del BCP o BN", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                cell_detaltalle.Colspan = 3;
                tabla_detalle.AddCell(cell_detaltalle);

                switch (entity1.VOUCHER == 1)
                {
                    case true: cell_detaltalle = new PdfPCell(imgCheck); break;
                    case false: cell_detaltalle = new PdfPCell(new Phrase("", font_texto_9)); break;
                }

                //cell_detaltalle = new PdfPCell(imgCheck);
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                cell_detaltalle.FixedHeight = 20;
                tabla_detalle.AddCell(cell_detaltalle);

                //ini Fila 14
                cell_detaltalle = new PdfPCell(new Phrase("10", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                tabla_detalle.AddCell(cell_detaltalle);

                cell_detaltalle = new PdfPCell(new Phrase("Observaciones", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                cell_detaltalle.Colspan = 2;
                tabla_detalle.AddCell(cell_detaltalle);

                cell_detaltalle = new PdfPCell(new Phrase(_valor31Valor, font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                tabla_detalle.AddCell(cell_detaltalle);

                cell_detaltalle = new PdfPCell(new Phrase("", font_texto_9));
                cell_detaltalle.Border = PdfPCell.RECTANGLE;
                cell_detaltalle.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_detaltalle.VerticalAlignment = Element.ALIGN_TOP;
                cell_detaltalle.FixedHeight = 20;
                tabla_detalle.AddCell(cell_detaltalle);

                cell_general = new PdfPCell(tabla_detalle);
                cell_general.Border = PdfPCell.NO_BORDER;
                cell_general.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_general.VerticalAlignment = Element.ALIGN_CENTER;
                //cell_general.CellEvent = new CustomBorder(solid_marco, solid_marco, solid_marco, solid_marco);
                //cell_general.FixedHeight = document.PageSize.Height - document.TopMargin - document.BottomMargin;
                cell_general.PaddingBottom = 10;
                cell_general.PaddingTop = 10;
                cell_general.PaddingLeft = 20;
                cell_general.PaddingRight = 20;
                tabla_general.AddCell(cell_general);

                document.Add(tabla_general);
                document.Close();

            }
            catch (Exception ex)
            {
                log.Error(ex.Message);
                if (document != null)
                    document.Close();
            }
            return arrayOutputStream_o;
        }
    }
}