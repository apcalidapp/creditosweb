using iTextSharp.text.pdf;
using iTextSharp.text;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class DocumentoLiqValidacion
    {
        public MemoryStream DocLiqValidacion(LiqValidacion liqValidacion)
        {
            MemoryStream arrayOutputStream_o = new MemoryStream();
            Document document = new Document(PageSize.A4);

            try
            {

                document.SetMargins(40, 40, 90, 20);
                PdfWriter writer = PdfWriter.GetInstance(document, arrayOutputStream_o);
                writer.PageEvent = new HeaderPAPageEvent();
                document.Open();

                //BaseColor color_principal=new BaseColor(0, 114, 188);
                Font letra_comunicado = FontFactory.GetFont("Arial", 12F, Font.BOLD);

                float[] columnWidths = { 0.9f, 0.1f, 2f };
                PdfPTable datos = new PdfPTable(columnWidths);
                datos.WidthPercentage = 100f;
                datos.DefaultCell.UseAscender = true;
                datos.DefaultCell.UseDescender = true;
                LineDash solid = new SolidLine();

                solid.setLineaWidth(0.5f);
                Font letra_bold = FontFactory.GetFont("Arial", 11F, Font.BOLD);
                //Font letra_pequena = FontFactory.GetFont("Helvetica", 6F, Font.NORMAL);
                Font letra_normal = FontFactory.GetFont("Arial", 10F, Font.NORMAL);
                Font letra_notas = FontFactory.GetFont("Arial", 9F, Font.NORMAL);
                Font font_texto_firma = FontFactory.GetFont("Arial", 10F, Font.NORMAL);
                Font font_texto_firma_negrita = FontFactory.GetFont("Arial", 10F, Font.BOLD);

                PdfPCell cell_x = new PdfPCell(new Phrase("PROCESO DE VALIDACIÓN DE LA LIQUIDACIÓN "));
                cell_x.Border = PdfPCell.NO_BORDER;
                cell_x.Colspan = 3;
                cell_x.PaddingBottom = 10;
                cell_x.VerticalAlignment = Element.ALIGN_TOP;
                cell_x.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_x.CellEvent = new CustomBorder(null, null, null, null);
                datos.AddCell(cell_x);


                cell_x = new PdfPCell(new Phrase("TIPO DE BENEFICIO", letra_normal));
                cell_x.Border = PdfPCell.NO_BORDER;
                cell_x.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_x.CellEvent = new CustomBorder(null, null, null, null);
                cell_x.PaddingBottom = 5;
                datos.AddCell(cell_x);

                cell_x = new PdfPCell(new Phrase(":", letra_normal));
                cell_x.Border = PdfPCell.NO_BORDER;
                cell_x.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_x.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_x.CellEvent = new CustomBorder(null, null, null, null);
                cell_x.PaddingBottom = 5;
                datos.AddCell(cell_x);

                cell_x = new PdfPCell(new Phrase(liqValidacion.BENEFDES, letra_normal));
                cell_x.Border = PdfPCell.NO_BORDER;
                cell_x.Colspan = 4;
                cell_x.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_x.CellEvent = new CustomBorder(null, null, null, null);
                cell_x.PaddingBottom = 5;
                datos.AddCell(cell_x);

                cell_x = new PdfPCell(new Phrase("DOCENTE", letra_normal));
                cell_x.Border = PdfPCell.NO_BORDER;
                cell_x.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_x.CellEvent = new CustomBorder(null, null, null, null);
                cell_x.PaddingBottom = 5;
                datos.AddCell(cell_x);

                cell_x = new PdfPCell(new Phrase(":", letra_normal));
                cell_x.Border = PdfPCell.NO_BORDER;
                cell_x.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_x.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_x.CellEvent = new CustomBorder(null, null, null, null);
                cell_x.PaddingBottom = 5;
                datos.AddCell(cell_x);

                cell_x = new PdfPCell(new Phrase(liqValidacion.ASOAPENOMDNI, letra_normal));
                cell_x.Border = PdfPCell.NO_BORDER;
                cell_x.Colspan = 4;
                cell_x.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_x.CellEvent = new CustomBorder(null, null, null, null);
                cell_x.PaddingBottom = 5;
                datos.AddCell(cell_x);

                cell_x = new PdfPCell(new Phrase("DNI", letra_normal));
                cell_x.Border = PdfPCell.NO_BORDER;
                cell_x.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_x.CellEvent = new CustomBorder(null, null, null, null);
                cell_x.PaddingBottom = 5;
                datos.AddCell(cell_x);

                cell_x = new PdfPCell(new Phrase(":", letra_normal));
                cell_x.Border = PdfPCell.NO_BORDER;
                cell_x.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_x.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_x.CellEvent = new CustomBorder(null, null, null, null);
                cell_x.PaddingBottom = 5;
                datos.AddCell(cell_x);

                cell_x = new PdfPCell(new Phrase(liqValidacion.ASODNI, letra_normal));
                cell_x.Border = PdfPCell.NO_BORDER;
                cell_x.Colspan = 4;
                cell_x.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_x.CellEvent = new CustomBorder(null, null, null, null);
                cell_x.PaddingBottom = 5;
                datos.AddCell(cell_x);

                cell_x = new PdfPCell(new Phrase("EXPEDIENTE VALIDADO POR", letra_normal));
                cell_x.Border = PdfPCell.NO_BORDER;
                cell_x.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_x.CellEvent = new CustomBorder(null, null, null, null);
                cell_x.PaddingBottom = 5;
                datos.AddCell(cell_x);

                cell_x = new PdfPCell(new Phrase(":", letra_normal));
                cell_x.Border = PdfPCell.NO_BORDER;
                cell_x.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_x.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_x.CellEvent = new CustomBorder(null, null, null, null);
                cell_x.PaddingBottom = 5;
                datos.AddCell(cell_x);

                cell_x = new PdfPCell(new Phrase(liqValidacion.NOMBRE_COMPLETO, letra_normal));
                cell_x.Border = PdfPCell.NO_BORDER;
                cell_x.Colspan = 4;
                cell_x.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_x.CellEvent = new CustomBorder(null, null, null, null);
                cell_x.PaddingBottom = 5;
                datos.AddCell(cell_x);

                cell_x = new PdfPCell(new Phrase("FECHA DE VALIDACIÓN", letra_normal));
                cell_x.Border = PdfPCell.NO_BORDER;
                cell_x.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_x.CellEvent = new CustomBorder(null, null, null, solid);
                cell_x.PaddingBottom = 15;
                datos.AddCell(cell_x);

                cell_x = new PdfPCell(new Phrase(":", letra_normal));
                cell_x.Border = PdfPCell.NO_BORDER;
                cell_x.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_x.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_x.CellEvent = new CustomBorder(null, null, null, solid);
                cell_x.PaddingBottom = 15;
                datos.AddCell(cell_x);

                cell_x = new PdfPCell(new Phrase(liqValidacion.FEC_VALI_LIQUID, letra_normal));
                cell_x.Border = PdfPCell.NO_BORDER;
                cell_x.Colspan = 4;
                cell_x.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_x.CellEvent = new CustomBorder(null, null, null, solid);
                cell_x.PaddingBottom = 15;
                datos.AddCell(cell_x);

                document.Add(datos);

                ////-----

                float[] columnVal = { 1, 4, 0.5f, 2 };
                PdfPTable datosV = new PdfPTable(columnVal);
                datosV.WidthPercentage = 100f;
                datosV.DefaultCell.UseAscender = true;
                datosV.DefaultCell.UseDescender = true;
                datosV.SpacingAfter = 10;

                PdfPCell cell_s = new PdfPCell(new Phrase(" ", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.Colspan = 4;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                datosV.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                datosV.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("1. TIPO DE BENEFICIO", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosV.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase(liqValidacion.TIPO_BENEFICIO, letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosV.AddCell(cell_s);


                cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                datosV.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                datosV.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("2. FECHA DE RESOLUCIÓN DE NOMBRAMIENTO", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosV.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase(liqValidacion.FECHA_RES_NOMB, letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosV.AddCell(cell_s);


                cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                datosV.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                datosV.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("3. FECHA DE RESOLUCIÓN DE CESE", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosV.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase(liqValidacion.FECHA_RES_CESE, letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosV.AddCell(cell_s);


                cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                datosV.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                datosV.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("4. REQUISITO POR TIPO DE BENEFICIO", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosV.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase(liqValidacion.REQUE_X_TIPO_BENEF, letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosV.AddCell(cell_s);


                cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                datosV.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                datosV.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("5. CÁLCULO DE BENEFICIO", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosV.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase(liqValidacion.CALC_BENEFICIO, letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosV.AddCell(cell_s);


                cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                datosV.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                datosV.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("6. DESCUENTOS EN EL CÁLCULO", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosV.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase(liqValidacion.DESC_CALCULO, letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosV.AddCell(cell_s);


                cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                datosV.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                datosV.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("7. MODALIDAD DE PAGO", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosV.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase(liqValidacion.MODA_PAGO, letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosV.AddCell(cell_s);


                cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                datosV.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                datosV.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("8. BENEFICIARIO A COBRAR", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosV.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase(liqValidacion.BENEF_A_COBRAR, letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosV.AddCell(cell_s);


                cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                datosV.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                datosV.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("9. VALIDACIÓN CON DATA MINEDU", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosV.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase(liqValidacion.VALIDA_DATA_MINEDU, letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosV.AddCell(cell_s);


                cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                datosV.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                datosV.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("10. OTRAS VALIDACIONES (especificar)\n    " + liqValidacion.TEXTO_OTRAS_VALIDA, letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosV.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase(liqValidacion.OTRAS_VALIDAC, letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosV.AddCell(cell_s);


                cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_s.Padding = 4;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                datosV.AddCell(cell_s);


                document.Add(datosV);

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