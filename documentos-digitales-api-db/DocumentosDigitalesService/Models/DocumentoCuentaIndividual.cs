using iTextSharp.text;
using iTextSharp.text.pdf;
using log4net.Repository.Hierarchy;
using System;
using System.Collections.Generic;
using System.IO;
using System.Web.UI.DataVisualization.Charting;
using System.Web.UI.WebControls;


namespace DocumentosDigitalesService.Models
{
    public class DocumentoCuentaIndividual
    {
        readonly log4net.ILog log = log4net.LogManager.GetLogger(
          System.Reflection.MethodBase.GetCurrentMethod().DeclaringType

      );

        public MemoryStream crearCuentaIndividual(CuentaCabecera cabecera, List<CuentaDetalle> detalles, CuentaResulTotal total, List<CuentaAportes> apo117List, bool flag)
        {
            MemoryStream arrayOutputStream_o = new MemoryStream();
            MemoryStream arrayOutputStream_e = new MemoryStream();
            Document document = new Document(PageSize.A4);
            try
            {
                document.SetMargins(40, 40, 15, 10);
                PdfWriter writer = PdfWriter.GetInstance(document, arrayOutputStream_o);
                HeaderPAPageEventV2 pageEvent = new HeaderPAPageEventV2();                
                writer.PageEvent = pageEvent;                
                document.Open();

                BaseColor color = new BaseColor(0, 53, 153);
                Font font_titulo = FontFactory.GetFont("Helvetica", 11F, Font.BOLD, color);
                Font font_subtitulo = FontFactory.GetFont("Helvetica", 10F, Font.BOLD, color);
                Font font_texto = FontFactory.GetFont("Helvetica", 7F, Font.NORMAL);
                Font font_texto_informacion = FontFactory.GetFont("Helvetica", 7F, Font.ITALIC);
                Font font_texto_min = FontFactory.GetFont("Helvetica", 5F, Font.NORMAL);
                Font font_texto_blanco = FontFactory.GetFont("Helvetica", 8F, Font.NORMAL, BaseColor.WHITE);
                Font font_texto_bold = FontFactory.GetFont("Helvetica", 7F, Font.BOLD);


                Paragraph parrafo = new Paragraph("ESTADO DE CUENTA INDIVIDUAL DE APORTES", font_titulo);
                parrafo.Alignment = Element.ALIGN_CENTER;
                document.Add(parrafo);

                parrafo = new Paragraph("(Monto en Soles)", font_subtitulo);
                parrafo.Alignment = Element.ALIGN_CENTER;
                parrafo.SpacingAfter = 15;
                document.Add(parrafo);

                parrafo = new Paragraph("1. DATOS PERSONALES", font_subtitulo);
                parrafo.Alignment = Element.ALIGN_LEFT;
                document.Add(parrafo);

                ILineDash solid = new SolidLine();
                solid.setColor(0, 53, 153);

                float[] columnWidths = { 2.5f, 0.2f, 6, 1.7f, 0.2f, 2.5f };
                PdfPTable table_personal = new PdfPTable(columnWidths);
                table_personal.WidthPercentage = 95;
                table_personal.DefaultCell.UseAscender = true;
                table_personal.DefaultCell.UseDescender = true;
                table_personal.SpacingBefore = 10;

                PdfPCell cell_p_1_1 = new PdfPCell(new Phrase("ASOCIADO", font_texto_bold));
                cell_p_1_1.Border = PdfPCell.NO_BORDER;
                cell_p_1_1.CellEvent = new CustomBorder(solid, null, solid, null);
                cell_p_1_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_p_1_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_p_1_1.PaddingLeft = 10;
                table_personal.AddCell(cell_p_1_1);

                PdfPCell cell_p_1_2 = new PdfPCell(new Phrase(":", font_texto_bold));
                cell_p_1_2.Border = PdfPCell.NO_BORDER;
                cell_p_1_2.CellEvent = new CustomBorder(null, null, solid, null);
                cell_p_1_2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_p_1_2.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_personal.AddCell(cell_p_1_2);

                PdfPCell cell_p_1_3 = new PdfPCell(new Phrase(cabecera.ASOAPENOMDNI, font_texto));
                cell_p_1_3.Border = PdfPCell.NO_BORDER;
                cell_p_1_3.CellEvent = new CustomBorder(null, null, solid, null);
                cell_p_1_3.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_p_1_3.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_personal.AddCell(cell_p_1_3);

                PdfPCell cell_p_1_4 = new PdfPCell(new Phrase("DNI", font_texto_bold));
                cell_p_1_4.Border = PdfPCell.NO_BORDER;
                cell_p_1_4.CellEvent = new CustomBorder(null, null, solid, null);
                cell_p_1_4.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_p_1_4.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_personal.AddCell(cell_p_1_4);

                PdfPCell cell_p_1_5 = new PdfPCell(new Phrase(":", font_texto_bold));
                cell_p_1_5.Border = PdfPCell.NO_BORDER;
                cell_p_1_5.CellEvent = new CustomBorder(null, null, solid, null);
                cell_p_1_5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_p_1_5.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_personal.AddCell(cell_p_1_5);

                PdfPCell cell_p_1_6 = new PdfPCell(new Phrase(cabecera.ASODNI, font_texto));
                cell_p_1_6.Border = PdfPCell.NO_BORDER;
                cell_p_1_6.CellEvent = new CustomBorder(null, solid, solid, null);
                cell_p_1_6.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_p_1_6.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_personal.AddCell(cell_p_1_6);

                PdfPCell cell_p_2_1 = new PdfPCell(new Phrase("DIRECCIÓN", font_texto_bold));
                cell_p_2_1.Border = PdfPCell.NO_BORDER;
                cell_p_2_1.CellEvent = new CustomBorder(solid, null, null, null);
                cell_p_2_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_p_2_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_p_2_1.PaddingLeft = 10;
                table_personal.AddCell(cell_p_2_1);

                PdfPCell cell_p_2_2 = new PdfPCell(new Phrase(":", font_texto_bold));
                cell_p_2_2.Border = PdfPCell.NO_BORDER;
                cell_p_2_2.CellEvent = new CustomBorder(null, null, null, null);
                cell_p_2_2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_p_2_2.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_personal.AddCell(cell_p_2_2);

                PdfPCell cell_p_2_3 = new PdfPCell(new Phrase(cabecera.ASODIR, font_texto));
                cell_p_2_3.Border = PdfPCell.NO_BORDER;
                cell_p_2_3.CellEvent = new CustomBorder(null, solid, null, null);
                cell_p_2_3.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_p_2_3.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_p_2_3.Colspan = 4;
                table_personal.AddCell(cell_p_2_3);

                PdfPCell cell_p_3_1 = new PdfPCell(new Phrase("DIST/PRO/DPTO", font_texto_bold));
                cell_p_3_1.Border = PdfPCell.NO_BORDER;
                cell_p_3_1.CellEvent = new CustomBorder(solid, null, null, solid);
                cell_p_3_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_p_3_1.VerticalAlignment = Element.ALIGN_TOP;
                cell_p_3_1.PaddingLeft = 10;
                table_personal.AddCell(cell_p_3_1);

                PdfPCell cell_p_3_2 = new PdfPCell(new Phrase(":", font_texto_bold));
                cell_p_3_2.Border = PdfPCell.NO_BORDER;
                cell_p_3_2.CellEvent = new CustomBorder(null, null, null, solid);
                cell_p_3_2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_p_3_2.VerticalAlignment = Element.ALIGN_TOP;
                table_personal.AddCell(cell_p_3_2);

                PdfPCell cell_p_4_3 = new PdfPCell(new Phrase(cabecera.UBIGEO_PERSONAL, font_texto));
                cell_p_4_3.Border = PdfPCell.NO_BORDER;
                cell_p_4_3.CellEvent = new CustomBorder(null, null, null, solid);
                cell_p_4_3.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_p_4_3.VerticalAlignment = Element.ALIGN_TOP;
                table_personal.AddCell(cell_p_4_3);

                PdfPCell cell_p_5_4 = new PdfPCell(new Phrase("TELÉFONO", font_texto_bold));
                cell_p_5_4.Border = PdfPCell.NO_BORDER;
                cell_p_5_4.CellEvent = new CustomBorder(null, null, null, solid);
                cell_p_5_4.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_p_5_4.VerticalAlignment = Element.ALIGN_TOP;
                table_personal.AddCell(cell_p_5_4);

                PdfPCell cell_p_6_5 = new PdfPCell(new Phrase(":", font_texto_bold));
                cell_p_6_5.Border = PdfPCell.NO_BORDER;
                cell_p_6_5.CellEvent = new CustomBorder(null, null, null, solid);
                cell_p_6_5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_p_6_5.VerticalAlignment = Element.ALIGN_TOP;
                table_personal.AddCell(cell_p_6_5);

                String telefono = "";
                if (cabecera.ASOTELF1 != null && !cabecera.ASOTELF1.Trim().Equals(""))
                    telefono = cabecera.ASOTELF1.Trim();
                if (cabecera.ASOTELF2 != null && !cabecera.ASOTELF2.Trim().Equals(""))
                {
                    if (telefono.Equals(""))
                        telefono = cabecera.ASOTELF2.Trim();
                    else
                        telefono = telefono + "\n" + cabecera.ASOTELF2.Trim();
                }

                PdfPCell cell_p_6_6 = new PdfPCell(new Phrase(telefono, font_texto));
                cell_p_6_6.Border = PdfPCell.NO_BORDER;
                cell_p_6_6.CellEvent = new CustomBorder(null, solid, null, solid);
                cell_p_6_6.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_p_6_6.VerticalAlignment = Element.ALIGN_TOP;
                table_personal.AddCell(cell_p_6_6);
                document.Add(table_personal);


                parrafo = new Paragraph("2. DATOS LABORALES", font_titulo);
                parrafo.Alignment = Element.ALIGN_LEFT;
                document.Add(parrafo);

                float[] widths_laboral = { 2.7f, 0.1f, 1.5f, 1.5f, 2f, 0.1f, 2.8f };
                PdfPTable table_laboral = new PdfPTable(widths_laboral);
                table_laboral.WidthPercentage = 95;
                table_laboral.DefaultCell.UseAscender = true;
                table_laboral.DefaultCell.UseDescender = true;
                table_laboral.SpacingBefore = 10;

                PdfPCell cell_l_1_1 = new PdfPCell(new Phrase("COD. MODULAR", font_texto_bold));
                cell_l_1_1.Border = PdfPCell.NO_BORDER;
                cell_l_1_1.CellEvent = new CustomBorder(solid, null, solid, null);
                cell_l_1_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_l_1_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_l_1_1.PaddingLeft = 10;
                table_laboral.AddCell(cell_l_1_1);

                PdfPCell cell_l_1_2 = new PdfPCell(new Phrase(":", font_texto_bold));
                cell_l_1_2.Border = PdfPCell.NO_BORDER;
                cell_l_1_2.CellEvent =new CustomBorder(null, null, solid, null);
                cell_l_1_2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_l_1_2.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_laboral.AddCell(cell_l_1_2);

                PdfPCell cell_l_1_3 = new PdfPCell(new Phrase(cabecera.ASOCODMOD, font_texto));
                cell_l_1_3.Border = PdfPCell.NO_BORDER;
                cell_l_1_3.CellEvent = new CustomBorder(null, null, solid, null);
                cell_l_1_3.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_l_1_3.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_l_1_3.Colspan = 2;
                table_laboral.AddCell(cell_l_1_3);

                PdfPCell cell_l_1_4 = new PdfPCell(new Phrase("NIVEL EDU", font_texto_bold));
                cell_l_1_4.Border = PdfPCell.NO_BORDER;
                cell_l_1_4.CellEvent = new CustomBorder(null, null, solid, null);
                cell_l_1_4.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_l_1_4.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_laboral.AddCell(cell_l_1_4);

                PdfPCell cell_l_1_5 = new PdfPCell(new Phrase(":", font_texto_bold));
                cell_l_1_5.Border = PdfPCell.NO_BORDER;
                cell_l_1_5.CellEvent = new CustomBorder(null, null, solid, null);
                cell_l_1_5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_l_1_5.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_laboral.AddCell(cell_l_1_5);

                PdfPCell cell_l_1_6 = new PdfPCell(new Phrase(cabecera.NIVEDU_DES, font_texto));
                cell_l_1_6.Border = PdfPCell.NO_BORDER;
                cell_l_1_6.CellEvent = new CustomBorder(null, solid, solid, null);
                cell_l_1_6.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_l_1_6.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_laboral.AddCell(cell_l_1_6);

                PdfPCell cell_l_2_1 = new PdfPCell(new Phrase("I.E.", font_texto_bold));
                cell_l_2_1.Border = PdfPCell.NO_BORDER;
                cell_l_2_1.CellEvent = new CustomBorder(solid, null, null, null);
                cell_l_2_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_l_2_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_l_2_1.PaddingLeft = 10;
                table_laboral.AddCell(cell_l_2_1);

                PdfPCell cell_l_2_2 = new PdfPCell(new Phrase(":", font_texto_bold));
                cell_l_2_2.Border = PdfPCell.NO_BORDER;
                cell_l_2_2.CellEvent = new CustomBorder(null, null, null, null);
                cell_l_2_2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_l_2_2.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_laboral.AddCell(cell_l_2_2);

                PdfPCell cell_l_2_3 = new PdfPCell(new Phrase(cabecera.IE, font_texto));
                cell_l_2_3.Border = PdfPCell.NO_BORDER;
                cell_l_2_3.CellEvent = new CustomBorder(null, solid, null, null);
                cell_l_2_3.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_l_2_3.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_l_2_3.Colspan = 5;
                table_laboral.AddCell(cell_l_2_3);

                PdfPCell cell_l_3_1 = new PdfPCell(new Phrase("DIST/PRO/DPTO", font_texto_bold));
                cell_l_3_1.Border = PdfPCell.NO_BORDER;
                cell_l_3_1.CellEvent = new CustomBorder(solid, null, null, null);
                cell_l_3_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_l_3_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_l_3_1.PaddingLeft = 10;
                table_laboral.AddCell(cell_l_3_1);

                PdfPCell cell_l_3_2 = new PdfPCell(new Phrase(":", font_texto_bold));
                cell_l_3_2.Border = PdfPCell.NO_BORDER;
                cell_l_3_2.CellEvent = new CustomBorder(null, null, null, null);
                cell_l_3_2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_l_3_2.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_laboral.AddCell(cell_l_3_2);

                PdfPCell cell_l_3_3 = new PdfPCell(new Phrase(cabecera.UBIGEO_LABORAL, font_texto));
                cell_l_3_3.Border = PdfPCell.NO_BORDER;
                cell_l_3_3.CellEvent = new CustomBorder(null, solid, null, null);
                cell_l_3_3.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_l_3_3.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_l_3_3.Colspan = 5;
                table_laboral.AddCell(cell_l_3_3);

                PdfPCell cell_l_4_1 = new PdfPCell(new Phrase("CENTRO POBLADO", font_texto_bold));
                cell_l_4_1.Border = PdfPCell.NO_BORDER;
                cell_l_4_1.CellEvent = new CustomBorder(solid, null, null, null);
                cell_l_4_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_l_4_1.VerticalAlignment = Element.ALIGN_TOP;
                cell_l_4_1.PaddingLeft = 10;
                table_laboral.AddCell(cell_l_4_1);

                PdfPCell cell_l_4_2 = new PdfPCell(new Phrase(":", font_texto_bold));
                cell_l_4_2.Border = PdfPCell.NO_BORDER;
                cell_l_4_2.CellEvent = new CustomBorder(null, null, null, null);
                cell_l_4_2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_l_4_2.VerticalAlignment = Element.ALIGN_TOP;
                table_laboral.AddCell(cell_l_4_2);

                PdfPCell cell_l_4_3 = new PdfPCell(new Phrase(cabecera.CENTRO_PROBLADO, font_texto));
                cell_l_4_3.Border = PdfPCell.NO_BORDER;
                cell_l_4_3.CellEvent = new CustomBorder(null, null, null, null);
                cell_l_4_3.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_l_4_3.VerticalAlignment = Element.ALIGN_TOP;
                table_laboral.AddCell(cell_l_4_3);

                PdfPCell cell_l_4_4 = new PdfPCell(new Phrase("UGEL", font_texto_bold));
                cell_l_4_4.Border = PdfPCell.NO_BORDER;
                cell_l_4_4.CellEvent = new CustomBorder(null, null, null, null);
                cell_l_4_4.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_l_4_4.VerticalAlignment = Element.ALIGN_TOP;
                cell_l_4_4.Colspan = 2;
                table_laboral.AddCell(cell_l_4_4);

                PdfPCell cell_l_4_5 = new PdfPCell(new Phrase(":", font_texto_bold));
                cell_l_4_5.Border = PdfPCell.NO_BORDER;
                cell_l_4_5.CellEvent = new CustomBorder(null, null, null, null);
                cell_l_4_5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_l_4_5.VerticalAlignment = Element.ALIGN_TOP;
                table_laboral.AddCell(cell_l_4_5);

                PdfPCell cell_l_4_6 = new PdfPCell(new Phrase(cabecera.UGEL, font_texto));
                cell_l_4_6.Border = PdfPCell.NO_BORDER;
                cell_l_4_6.CellEvent = new CustomBorder(null, solid, null, null);
                cell_l_4_6.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_l_4_6.VerticalAlignment = Element.ALIGN_TOP;
                table_laboral.AddCell(cell_l_4_6);

                PdfPCell cell_l_5_1 = new PdfPCell(new Phrase("NOMBRAMIENTO", font_texto_bold));
                cell_l_5_1.Border = PdfPCell.NO_BORDER;
                cell_l_5_1.CellEvent = new CustomBorder(solid, null, null, null);
                cell_l_5_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_l_5_1.VerticalAlignment = Element.ALIGN_TOP;
                cell_l_5_1.PaddingLeft = 10;
                table_laboral.AddCell(cell_l_5_1);

                PdfPCell cell_l_5_2 = new PdfPCell(new Phrase(":", font_texto_bold));
                cell_l_5_2.Border = PdfPCell.NO_BORDER;
                cell_l_5_2.CellEvent = new CustomBorder(null, null, null, null);
                cell_l_5_2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_l_5_2.VerticalAlignment = Element.ALIGN_TOP;
                table_laboral.AddCell(cell_l_5_2);

                PdfPCell cell_l_5_3 = new PdfPCell(new Phrase(cabecera.ASOFRESNOM, font_texto));
                cell_l_5_3.Border = PdfPCell.NO_BORDER;
                cell_l_5_3.CellEvent = new CustomBorder(null, null, null, null);
                cell_l_5_3.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_l_5_3.VerticalAlignment = Element.ALIGN_TOP;
                table_laboral.AddCell(cell_l_5_3);

                Chunk chunk1 = new Chunk("N° : ", font_texto_bold);
                Chunk chunk2 = new Chunk(cabecera.ASORESNOM, font_texto);
                parrafo = new Paragraph();
                parrafo.Add(chunk1); parrafo.Add(chunk2);

                PdfPCell cell_l_5_4 = new PdfPCell(parrafo);
                cell_l_5_4.Border = PdfPCell.NO_BORDER;
                cell_l_5_4.CellEvent = new CustomBorder(null, null, null, null);
                cell_l_5_4.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_l_5_4.VerticalAlignment = Element.ALIGN_TOP;
                table_laboral.AddCell(cell_l_5_4);

                PdfPCell cell_l_5_5 = new PdfPCell(new Phrase("ÚLTIMO APORTE", font_texto_bold));
                cell_l_5_5.Border = PdfPCell.NO_BORDER;
                cell_l_5_5.CellEvent = new CustomBorder(null, null, null, null);
                cell_l_5_5.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_l_5_5.VerticalAlignment = Element.ALIGN_TOP;
                table_laboral.AddCell(cell_l_5_5);

                PdfPCell cell_l_5_6 = new PdfPCell(new Phrase(":", font_texto_bold));
                cell_l_5_6.Border = PdfPCell.NO_BORDER;
                cell_l_5_6.CellEvent = new CustomBorder(null, null, null, null);
                cell_l_5_6.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_l_5_6.VerticalAlignment = Element.ALIGN_TOP;
                table_laboral.AddCell(cell_l_5_6);

                PdfPCell cell_l_5_7 = new PdfPCell(new Phrase(cabecera.ULTIMO_APORTE, font_texto));
                cell_l_5_7.Border = PdfPCell.NO_BORDER;
                cell_l_5_7.CellEvent = new CustomBorder(null, solid, null, null);
                cell_l_5_7.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_l_5_7.VerticalAlignment = Element.ALIGN_TOP;
                table_laboral.AddCell(cell_l_5_7);

                PdfPCell cell_l_6_1 = new PdfPCell(new Phrase("AÑOS DE NOMBRAMIENTO", font_texto_bold));
                cell_l_6_1.Border = PdfPCell.NO_BORDER;
                cell_l_6_1.CellEvent = new CustomBorder(solid, null, null, solid);
                cell_l_6_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_l_6_1.VerticalAlignment = Element.ALIGN_TOP;
                cell_l_6_1.PaddingLeft = 10;
                table_laboral.AddCell(cell_l_6_1);

                PdfPCell cell_l_6_2 = new PdfPCell(new Phrase(":", font_texto_bold));
                cell_l_6_2.Border = PdfPCell.NO_BORDER;
                cell_l_6_2.CellEvent = new CustomBorder(null, null, null, solid);
                cell_l_6_2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_l_6_2.VerticalAlignment = Element.ALIGN_TOP;
                table_laboral.AddCell(cell_l_6_2);

                PdfPCell cell_l_6_3 = new PdfPCell(new Phrase(cabecera.ANIO_NOMBRAMIENTO, font_texto));
                cell_l_6_3.Border = PdfPCell.NO_BORDER;
                cell_l_6_3.CellEvent = new CustomBorder(null, null, null, solid);
                cell_l_6_3.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_l_6_3.VerticalAlignment = Element.ALIGN_TOP;
                //cell_l_6_3.Colspan(2);
                table_laboral.AddCell(cell_l_6_3);

                PdfPCell cell_l_6_4 = new PdfPCell(new Phrase("CARTA DE AUTORIZACIÓN DSCTO", font_texto_bold));
                cell_l_6_4.Border = PdfPCell.NO_BORDER;
                cell_l_6_4.CellEvent = new CustomBorder(null, null, null, solid);
                cell_l_6_4.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_l_6_4.VerticalAlignment = Element.ALIGN_TOP;
                cell_l_6_4.Colspan = 2;
                table_laboral.AddCell(cell_l_6_4);

                PdfPCell cell_l_6_5 = new PdfPCell(new Phrase(":", font_texto_bold));
                cell_l_6_5.Border = PdfPCell.NO_BORDER;
                cell_l_6_5.CellEvent = new CustomBorder(null, null, null, solid);
                cell_l_6_5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_l_6_5.VerticalAlignment = Element.ALIGN_TOP;
                table_laboral.AddCell(cell_l_6_5);

                PdfPCell cell_l_6_6 = new PdfPCell(new Phrase(cabecera.CARTA_AUTORIZACION, font_texto));
                cell_l_6_6.Border = PdfPCell.NO_BORDER;
                cell_l_6_6.CellEvent = new CustomBorder(null, solid, null, solid);
                cell_l_6_6.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_l_6_6.VerticalAlignment = Element.ALIGN_TOP;
                table_laboral.AddCell(cell_l_6_6);
                document.Add(table_laboral);


                parrafo = new Paragraph("3. SALDO DE LA CUENTA INDIVIDUAL", font_titulo);
                parrafo.Alignment = Element.ALIGN_LEFT;
                document.Add(parrafo);

                ILineDash solid_ci = new SolidLine();
                solid_ci.setColor(0, 53, 153);
                solid_ci.setLineaWidth(0.7f);
                float[] widths_ci = { 4, 2, 2, 2, 2 };
                PdfPTable table_cuenta = new PdfPTable(widths_ci);
                //table_cuenta.WidthPercentage(80);
                table_cuenta.DefaultCell.UseAscender = true;
                table_cuenta.DefaultCell.UseDescender = true;

                PdfPCell cell_c_1_1 = new PdfPCell(new Phrase("DESCRIPCIÓN", font_texto_bold));
                cell_c_1_1.Border = PdfPCell.NO_BORDER;
                cell_c_1_1.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, solid_ci);
                cell_c_1_1.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_c_1_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_cuenta.AddCell(cell_c_1_1);

                PdfPCell cell_c_1_2 = new PdfPCell(new Phrase("INTERÉS", font_texto_bold));
                cell_c_1_2.Border = PdfPCell.NO_BORDER;
                cell_c_1_2.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, solid_ci);
                cell_c_1_2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_c_1_2.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_cuenta.AddCell(cell_c_1_2);


                Phrase phrase = new Phrase();
                phrase.Add(new Chunk("BONUS", font_texto_bold));
                /*Chunk superindice = new Chunk("(1)", font_texto_min);
                superindice.SetTextRise(4); // Ajusta el valor según sea necesario para la posición del superíndice
                phrase.Add(superindice);*/


                PdfPCell cell_c_1_3 = new PdfPCell(phrase);
                cell_c_1_3.Border = PdfPCell.NO_BORDER;
                cell_c_1_3.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, solid_ci);
                cell_c_1_3.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_c_1_3.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_cuenta.AddCell(cell_c_1_3);

                PdfPCell cell_c_1_4 = new PdfPCell(new Phrase("APORTES", font_texto_bold));
                cell_c_1_4.Border = PdfPCell.NO_BORDER;
                cell_c_1_4.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, solid_ci);
                cell_c_1_4.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_c_1_4.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_cuenta.AddCell(cell_c_1_4);

                PdfPCell cell_c_1_5 = new PdfPCell(new Phrase("SALDO", font_texto_bold));
                cell_c_1_5.Border = PdfPCell.NO_BORDER;
                cell_c_1_5.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, solid_ci);
                cell_c_1_5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_c_1_5.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_cuenta.AddCell(cell_c_1_5);

                for (int i = 0; i < detalles.Count; i++)
                {
                    CuentaDetalle detalle = detalles[i];

                    if (detalle.INTERES != null && detalle.BONUS != null && detalle.APORTE != null && detalle.SALDO != null)
                    {
                        PdfPCell cell = new PdfPCell(new Phrase(detalle.DESCRIPCION, font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(solid_ci, solid_ci, null, null);
                        cell.HorizontalAlignment = Element.ALIGN_LEFT;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_cuenta.AddCell(cell);

                        cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", detalle.INTERES), font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(solid_ci, solid_ci, null, null);
                        cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_cuenta.AddCell(cell);

                        cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", detalle.BONUS), font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(solid_ci, solid_ci, null, null);
                        cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_cuenta.AddCell(cell);

                        cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", detalle.APORTE), font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(solid_ci, solid_ci, null, null);
                        cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_cuenta.AddCell(cell);

                        cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", detalle.SALDO), font_texto));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(solid_ci, solid_ci, null, null);
                        cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_cuenta.AddCell(cell);
                    }
                }

                PdfPCell cell_c_3_1 = new PdfPCell(new Phrase("TOTALES", font_texto_bold));
                string.Format("{0:#,##0.00}", PdfPCell.NO_BORDER);
                cell_c_3_1.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, solid_ci);
                cell_c_3_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_c_3_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_cuenta.AddCell(cell_c_3_1);

                PdfPCell cell_c_3_2 = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", total.INTERESES), font_texto_bold));
                cell_c_3_2.Border = PdfPCell.NO_BORDER;
                cell_c_3_2.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, solid_ci);
                cell_c_3_2.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_c_3_2.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_cuenta.AddCell(cell_c_3_2);

                PdfPCell cell_c_3_3 = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", total.BONOS), font_texto_bold));
                cell_c_3_3.Border = PdfPCell.NO_BORDER;
                cell_c_3_3.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, solid_ci);
                cell_c_3_3.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_c_3_3.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_cuenta.AddCell(cell_c_3_3);

                PdfPCell cell_c_3_4 = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", total.APORTES), font_texto_bold));
                cell_c_3_4.Border = PdfPCell.NO_BORDER;
                cell_c_3_4.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, solid_ci);
                cell_c_3_4.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_c_3_4.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_cuenta.AddCell(cell_c_3_4);

                PdfPCell cell_c_3_5 = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", total.SALDO), font_texto_bold));
                cell_c_3_5.Border = PdfPCell.NO_BORDER;
                cell_c_3_5.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, solid_ci);
                cell_c_3_5.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_c_3_5.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_cuenta.AddCell(cell_c_3_5);

                PdfPCell cell_c_4_1 = new PdfPCell(new Phrase("SALDO A " + cabecera.SALDOA + " S/ " + string.Format("{0:#,##0.00}", total.TOTAL), font_texto_bold));
                cell_c_4_1.Border = PdfPCell.NO_BORDER;
                cell_c_4_1.CellEvent = new CustomBorder(null, null, null, null);
                cell_c_4_1.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_c_4_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_c_4_1.Colspan = 5;
                table_cuenta.AddCell(cell_c_4_1);

                PdfPCell cell_c_5_1 = new PdfPCell(new Phrase("Total aportes no descontados S/ " + string.Format("{0:#,##0.00}", cabecera.MONPEN), font_texto));
                cell_c_5_1.Border = PdfPCell.NO_BORDER;
                cell_c_5_1.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, solid_ci);
                cell_c_5_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_c_5_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_c_5_1.Colspan= 2;
                table_cuenta.AddCell(cell_c_5_1);

                PdfPCell cell_c_5_2 = new PdfPCell();
                cell_c_5_2.Border = PdfPCell.NO_BORDER;
                cell_c_5_2.CellEvent = new CustomBorder(null, null, null, null);
                cell_c_5_2.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_c_5_2.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_c_5_2.Colspan = 3;
                table_cuenta.AddCell(cell_c_5_2);

                string texto_corte = "Estimado Docente: La información de su estado de cuenta individual estadístico se visualiza de manera trimestral. Actualmente, la información está al corte del " + cabecera.TRIMCORTE + " trimestre, con fecha de generación " + cabecera.ULTMESGEN + ".";
                PdfPCell cell_c_5_3 = new PdfPCell(new Phrase(texto_corte, font_texto_informacion));
                cell_c_5_3.Border = PdfPCell.NO_BORDER;
                cell_c_5_3.CellEvent = new CustomBorder(null, null, null, null);
                cell_c_5_3.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_c_5_3.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_c_5_3.Colspan = 5;
                table_cuenta.AddCell(cell_c_5_3);

                /*
                PdfPCell cell_c_5_3 = new PdfPCell(new Phrase("(1) Valor estimado del bonus marzo y junio 2024 a la espera de la aprobación de la SBS de los Estados Financieros del 2023.", font_texto));
                cell_c_5_3.Border = PdfPCell.NO_BORDER;
                cell_c_5_3.CellEvent = new CustomBorder(null, null, null, null);
                cell_c_5_3.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_c_5_3.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_c_5_3.Colspan = 5;
                cell_c_5_3.PaddingTop = 5;
                table_cuenta.AddCell(cell_c_5_3);*/


                PdfPTable table_ci = new PdfPTable(1);
                table_ci.WidthPercentage = 95;
                table_ci.DefaultCell.UseAscender = true;
                table_ci.DefaultCell.UseDescender = true;
                table_ci.SpacingBefore = 10;

                PdfPCell cell_ci_1 = new PdfPCell(table_cuenta);
                cell_ci_1.Border = PdfPCell.NO_BORDER;
                cell_ci_1.CellEvent = new CustomBorder(solid, solid, solid, solid);
                cell_ci_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_ci_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_ci_1.Padding = 10;
                table_ci.AddCell(cell_ci_1);

                document.Add(table_ci);


                parrafo = new Paragraph("4. ESTRUCTURA DE LA CUENTA INDIVIDUAL", font_titulo);
                parrafo.Alignment = Element.ALIGN_LEFT;
                document.Add(parrafo);

                // Crear el gráfico de pastel en 3D
                Chart chart = new Chart();
                chart.Width = new Unit(470);
                chart.Height = new Unit(125);

                // Agregar el área de gráfico al gráfico
                chart.ChartAreas.Add(new ChartArea());

                // Configurar el tamaño y la posición del área del gráfico
                chart.ChartAreas[0].Position = new ElementPosition(0, -30, 95, 160);

                // Configurar el tamaño y la posición del área de trazado interno
                //chart.ChartAreas[0].InnerPlotPosition = new ElementPosition(0, 0, 100, 100);

                // Agregar los datos al gráfico
                string[] categorias = { "Aportes", "Bonus", "Interés"};
                decimal?[] valores = { total.APO, total.BON, total.INTE };

                Series series = new Series();
                series.ChartType = SeriesChartType.Pie;

                for (int i = 0; i < categorias.Length; i++)
                {
                    DataPoint dataPoint = new DataPoint();
                    dataPoint.AxisLabel = categorias[i];
                    dataPoint.YValues = new double[] { (double)valores[i] };
                    dataPoint.Label = categorias[i]+" " + (float)valores[i]+"%"; // Muestra el nombre de la categoría en la etiqueta

                    // Configurar la propiedad PieLabelStyle para mostrar la etiqueta fuera del gráfico
                    dataPoint.SetCustomProperty("PieLabelStyle", "Outside");
                    dataPoint.Font = new System.Drawing.Font("Arial", 9, System.Drawing.FontStyle.Bold);

                    // Personalizar el color de cada categoría
                    if (i == 0)                    
                        dataPoint.Color = System.Drawing.ColorTranslator.FromHtml("#FF5555");                            
                    else if (i == 1)                  
                        dataPoint.Color = System.Drawing.ColorTranslator.FromHtml("#5555FF");                    
                    else if (i == 2)                   
                        dataPoint.Color = System.Drawing.ColorTranslator.FromHtml("#55FF55"); 
                    

                    series.Points.Add(dataPoint);
                }
                
                // Configurar opciones adicionales para la serie
                series.IsValueShownAsLabel = true; // Muestra las etiquetas de las categorías
               
                chart.Series.Add(series);

                // Configurar opciones adicionales para el gráfico en 3D
                chart.ChartAreas[0].Area3DStyle.Enable3D = true;
                chart.ChartAreas[0].Area3DStyle.Inclination = 65;
                chart.ChartAreas[0].Area3DStyle.Rotation = 45;

                // Generar la imagen del gráfico
                MemoryStream memoryStream = new MemoryStream();
                chart.SaveImage(memoryStream, ChartImageFormat.Jpeg);
              

                //Crear una instancia de iTextSharp Image utilizando el MemoryStream
                iTextSharp.text.Image chartImage = iTextSharp.text.Image.GetInstance(memoryStream.ToArray());
                //document.Add(chartImage);



                PdfPTable table_grafico = new PdfPTable(1);
                table_grafico.WidthPercentage = 100;
                table_grafico.DefaultCell.UseAscender = true;
                table_grafico.DefaultCell.UseDescender = true;

                PdfPCell cell_g_1 = new PdfPCell(chartImage);
                cell_g_1.Border = PdfPCell.NO_BORDER;
                cell_g_1.CellEvent = new CustomBorder(null, null, null, null);
                cell_g_1.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_g_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_grafico.AddCell(cell_g_1);

                PdfPCell cell_g_2 = new PdfPCell(new Phrase("Rentabilidad Acumulada = ((" + string.Format("{0:#,##0.00}", total.SALDO) + "/" + string.Format("{0:#,##0.00}", total.APORTES) + ")-1)*100=" + string.Format("{0:#,##0.00}", total.RENTABILIDAD) + " %", font_texto));
                cell_g_2.Border = PdfPCell.NO_BORDER;
                cell_g_2.CellEvent = new CustomBorder(null, null, null, null);
                cell_g_2.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_g_2.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_grafico.AddCell(cell_g_2);

                PdfPTable table_e = new PdfPTable(1);
                table_e.WidthPercentage = 95;
                table_e.DefaultCell.UseAscender = true;
                table_e.DefaultCell.UseDescender = true;
                table_e.SpacingBefore = 10;

                PdfPCell cell_e_1 = new PdfPCell(table_grafico);
                cell_e_1.Border = PdfPCell.NO_BORDER;
                cell_e_1.CellEvent = new CustomBorder(solid, solid, solid, solid);
                cell_e_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_e_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_e_1.Padding = 10;
                table_e.AddCell(cell_e_1);

                document.Add(table_e);


                parrafo = new Paragraph("5. INFORMACIÓN IMPORTANTE", font_titulo);
                parrafo.Alignment = Element.ALIGN_LEFT;
                document.Add(parrafo);

                PdfPTable table_fecha = new PdfPTable(1);
                table_fecha.WidthPercentage = 95;
                table_fecha.DefaultCell.UseAscender = true;
                table_fecha.DefaultCell.UseDescender = true;

                PdfPCell cell_fecha_1 = new PdfPCell(new Phrase("Fecha de generación:" + cabecera.FECHAGENERACION, font_texto));
                cell_fecha_1.Border = PdfPCell.NO_BORDER;
                cell_fecha_1.CellEvent = new CustomBorder(null, null, null, null);
                cell_fecha_1.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_fecha_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_fecha.AddCell(cell_fecha_1);
                document.Add(table_fecha);



                PdfPTable table_x = new PdfPTable(new float[] { 0.3f, 10 });
                table_x.WidthPercentage = 95;
                table_x.DefaultCell.UseAscender = true;
                table_x.DefaultCell.UseDescender = true;

                PdfPCell cell_x_4_1a = new PdfPCell(new Phrase("a.", font_texto_informacion));
                cell_x_4_1a.Border = PdfPCell.NO_BORDER;
                cell_x_4_1a.CellEvent = new CustomBorder(null, null, null, null);
                cell_x_4_1a.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_x_4_1a.VerticalAlignment = Element.ALIGN_TOP;
                cell_x_4_1a.Padding = 0;
                table_x.AddCell(cell_x_4_1a);

                PdfPCell cell_x_4_2a = new PdfPCell(new Phrase(texto_corte, font_texto_informacion));
                cell_x_4_2a.Border = PdfPCell.NO_BORDER;
                cell_x_4_2a.CellEvent = new CustomBorder(null, null, null, null);
                cell_x_4_2a.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell_x_4_2a.VerticalAlignment = Element.ALIGN_TOP;
                cell_x_4_2a.Padding = 0;
                table_x.AddCell(cell_x_4_2a);

                PdfPCell cell_x_1_1 = new PdfPCell(new Phrase("b.", font_texto_informacion));
                cell_x_1_1.Border = PdfPCell.NO_BORDER;
                cell_x_1_1.CellEvent = new CustomBorder(null, null, null, null);
                cell_x_1_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_x_1_1.VerticalAlignment  =  Element.ALIGN_TOP;
                cell_x_1_1.Padding = 0;
                table_x.AddCell(cell_x_1_1);

                PdfPCell cell_x_1_2 = new PdfPCell(new Phrase("Verificar los datos laborales, de no ser lo correcto actualizarlos remitiendo la resolución de nombramiento como docente al correo electrónico actualizaciondedatos@derrama.org.pe. Asimismo, tener en cuenta que el monto informado en su Cuenta Individual se recalculará dependiendo de: la fecha de nombramiento, fecha de cese definitivo y la devolución o extorno de los aportes realizados.", font_texto_informacion));
                cell_x_1_2.Border = PdfPCell.NO_BORDER;
                cell_x_1_2.CellEvent = new CustomBorder(null, null, null, null);
                cell_x_1_2.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell_x_1_2.VerticalAlignment = Element.ALIGN_TOP;
                cell_x_1_2.Padding = 0;
                table_x.AddCell(cell_x_1_2);

                PdfPCell cell_x_2_1 = new PdfPCell(new Phrase("c.", font_texto_informacion));
                cell_x_2_1.Border = PdfPCell.NO_BORDER;
                cell_x_2_1.CellEvent = new CustomBorder(null, null, null, null);
                cell_x_2_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_x_2_1.VerticalAlignment = Element.ALIGN_TOP;
                cell_x_2_1.Padding = 0;
                table_x.AddCell(cell_x_2_1);

                PdfPCell cell_x_2_2 = new PdfPCell(new Phrase("Si usted no aporta más de 3 meses consecutivos, su Cuenta Individual no generará rentabilidad de acuerdo con nuestros procedimientos y disposiciones vigentes.", font_texto_informacion));
                cell_x_2_2.Border = PdfPCell.NO_BORDER;
                cell_x_2_2.CellEvent = new CustomBorder(null, null, null, null);
                cell_x_2_2.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell_x_2_2.VerticalAlignment = Element.ALIGN_TOP;
                cell_x_2_2.Padding = 0;
                table_x.AddCell(cell_x_2_2);

                PdfPCell cell_x_3_1 = new PdfPCell(new Phrase("d.", font_texto_informacion));
                cell_x_3_1.Border = PdfPCell.NO_BORDER;
                cell_x_3_1.CellEvent = new CustomBorder(null, null, null, null);
                cell_x_3_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_x_3_1.VerticalAlignment = Element.ALIGN_TOP;
                cell_x_3_1.Padding = 0;
                table_x.AddCell(cell_x_3_1);

                PdfPCell cell_x_3_2 = new PdfPCell(new Phrase("La Carta de Autorización de descuento y el estar al día en sus aportes le permite incrementar su Cuenta Individual y el derecho a los Beneficios extraordinarios por Fallecimiento e Invalidez, asimismo a los servicios que brinda nuestra institución.", font_texto_informacion));
                cell_x_3_2.Border = PdfPCell.NO_BORDER;
                cell_x_3_2.CellEvent = new CustomBorder(null, null, null, null);
                cell_x_3_2.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell_x_3_2.VerticalAlignment = Element.ALIGN_TOP;
                cell_x_3_2.Padding = 0;
                table_x.AddCell(cell_x_3_2);

                PdfPCell cell_x_4_1 = new PdfPCell(new Phrase("e.", font_texto_informacion));
                cell_x_4_1.Border = PdfPCell.NO_BORDER;
                cell_x_4_1.CellEvent = new CustomBorder(null, null, null, null);
                cell_x_4_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_x_4_1.VerticalAlignment = Element.ALIGN_TOP;
                cell_x_4_1.Padding = 0;
                table_x.AddCell(cell_x_4_1);

                PdfPCell cell_x_4_2 = new PdfPCell(new Phrase("Si tuviera alguna consulta, sírvase acercarse a cualquier de nuestras oficinas a nivel nacional o comunicarse a los telf.: 219-0200 opción 1", font_texto_informacion));
                cell_x_4_2.Border = PdfPCell.NO_BORDER;
                cell_x_4_2.CellEvent = new CustomBorder(null, null, null, null);
                cell_x_4_2.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell_x_4_2.VerticalAlignment = Element.ALIGN_TOP;
                cell_x_4_2.Padding = 0;
                table_x.AddCell(cell_x_4_2);

                PdfPCell cell_x_5_1 = new PdfPCell(new Phrase(cabecera.LIQUIDACION, font_texto_bold));
                cell_x_5_1.Border = PdfPCell.NO_BORDER;
                cell_x_5_1.CellEvent = new CustomBorder(null, null, null, null);
                cell_x_5_1.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_x_5_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_x_5_1.Colspan = 2;
                table_x.AddCell(cell_x_5_1);


                PdfPTable table_i = new PdfPTable(1);
                table_i.WidthPercentage = 95;
                table_i.DefaultCell.UseAscender = true;
                table_i.DefaultCell.UseDescender = true;
                table_i.SpacingAfter = 5;

                PdfPCell cell_i_1 = new PdfPCell(table_x);
                cell_i_1.Border = PdfPCell.NO_BORDER;
                cell_i_1.CellEvent = new CustomBorder(solid, solid, solid, solid);
                cell_i_1.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell_i_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_i_1.Padding = 5;
                table_i.AddCell(cell_i_1);

                document.Add(table_i);


                solid_ci = new SolidLine();
                solid_ci.setLineaWidth(0.7f);


                PdfPTable table_ev = new PdfPTable(26);
                table_ev.WidthPercentage = 95;
                table_ev.DefaultCell.UseAscender = true;
                table_ev.DefaultCell.UseDescender = true;

                String primeranio = "";
                String ultimoanio = "";
                if (apo117List != null && apo117List.Count > 0)
                {
                    primeranio = apo117List[0].APOANO;
                    ultimoanio = apo117List[apo117List.Count - 1].APOANO;

                    PdfPCell cell = new PdfPCell(new Phrase("(*) EVOLUCIÓN DE LOS APORTES MENSUALES (PERIODO " + primeranio + " - " + ultimoanio + ")", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    cell.Colspan = 26;
                    table_ev.AddCell(cell);                                      

                    for (int j = 0; j < apo117List.Count; j++)
                    {
                        CuentaAportes apo117 = apo117List[j];
                        cell = new PdfPCell(new Phrase(apo117.APOANO, font_texto_min));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, solid_ci);
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell.BackgroundColor = BaseColor.LIGHT_GRAY;
                        table_ev.AddCell(cell);
                    }
                    for (int j = 0; j < apo117List.Count; j++)
                    {
                        CuentaAportes apo117 = apo117List[j];
                        cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", apo117.APOVALOR), font_texto_min));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, solid_ci);
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        table_ev.AddCell(cell);
                    }
                }

                solid_ci = new SolidLine();
                solid_ci.setColor(0, 53, 153);
                solid_ci.setLineaWidth(0.7f);

                PdfPTable table_z = new PdfPTable(1);
                table_z.WidthPercentage = 95;
                table_z.DefaultCell.UseAscender = true;
                table_z.DefaultCell.UseDescender = true;
                table_z.SpacingAfter = 5;

                PdfPCell cell_z_1 = new PdfPCell(table_ev);
                cell_z_1.Border = PdfPCell.NO_BORDER;
                cell_z_1.CellEvent = new CustomBorder(solid_ci, solid_ci, solid_ci, solid_ci);
                cell_z_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_z_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_z_1.Padding = 5;
                table_z.AddCell(cell_z_1);

                document.Add(table_z);


                PdfPTable table_y = new PdfPTable(1);
                table_y.WidthPercentage = 95;
                table_y.DefaultCell.UseAscender = true;
                table_y.DefaultCell.UseDescender = true;                

                PdfPCell cell_y_1 = new PdfPCell(new Phrase("Av. Gregorio Escobedo 598, Jesús María - Lima Teléf. Central 219-0200", font_texto_blanco));
                cell_y_1.Border = PdfPCell.NO_BORDER;
                cell_y_1.CellEvent = new CustomBorder(solid, solid, solid, null);
                cell_y_1.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_y_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_y_1.PaddingTop = 5;
                cell_y_1.BackgroundColor = new BaseColor(0, 53, 153);
                table_y.AddCell(cell_y_1);

                PdfPCell cell_y_2 = new PdfPCell(new Phrase("Oficina de Previsión Social", font_texto_blanco));
                cell_y_2.Border = PdfPCell.NO_BORDER;
                cell_y_2.CellEvent = new CustomBorder(solid, solid, null, solid);
                cell_y_2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_y_2.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_y_2.PaddingBottom = 5;
                cell_y_2.BackgroundColor = new BaseColor(0, 53, 153);
                table_y.AddCell(cell_y_2);

                document.Add(table_y);

                document.Close();

                if (flag)
                {
                    try
                    {
                        PdfReader.unethicalreading = true;
                        PdfReader reader = new PdfReader(arrayOutputStream_o.ToArray());
                        PdfStamper stamper = new PdfStamper(reader, arrayOutputStream_e);
                        stamper.SetEncryption(PdfWriter.STRENGTH128BITS, cabecera.ASODNI, null, PdfWriter.ALLOW_PRINTING);
                        stamper.Close();
                        reader.Close();
                        /*File file =new File(pdf_original); 
                        while(file.exists()){
                            file.delete();
                        }*/
                    }
                    catch (Exception ex)
                    {                       
                        log.Info(ex.Message);
                    }

                    return arrayOutputStream_e;
                }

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