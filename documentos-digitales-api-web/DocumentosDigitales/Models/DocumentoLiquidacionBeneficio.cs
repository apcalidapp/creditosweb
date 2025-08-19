
using iTextSharp.text;
using iTextSharp.text.pdf;
using iTextSharp.text.pdf.draw;
using log4net;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection.Emit;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class DocumentoLiquidacionBeneficio
    {
        readonly log4net.ILog log = log4net.LogManager.GetLogger(
          System.Reflection.MethodBase.GetCurrentMethod().DeclaringType);

        public MemoryStream DocLiquidacionBeneficio(LiquidacionCabecera cabecera, 
                                                    List<LiquidacionDetalleBeneficio> detallesBeneficio, 
                                                    List<LiquidacionDetalleDevolucion> detallesDevolucion,
                                                    List<LiquidacionDetalleDescuentos> detallesdecuento,
                                                    List<LiquidacionDetalleFormaPago>  detallesFormaPago,
                                                    List<LiquidacionDetalleRetJudicial> detallesJudicial,
                                                    List<LiquidacionDetalleObservacion> detallesObservacion
                                                    )

        {
            MemoryStream arrayOutputStream_o = new MemoryStream();
            Document document = new Document(PageSize.A4);
            try
            {
                document.SetMargins(20, 20, 90, 10);
                PdfWriter writer = PdfWriter.GetInstance(document, arrayOutputStream_o);
                PreCabecera objCab = new PreCabecera();
                objCab.NUMEROBENEFICIO = cabecera.LIQBEN;
                objCab.BENEFDES = cabecera.DESBEN;
                objCab.FECHA = cabecera.HREG;
                objCab.ORIGEN = cabecera.ORIEXP;
                writer.PageEvent = new HeaderNAPageEventV5(objCab);
                document.Open();

                //BaseColor color_principal=new BaseColor(0, 114, 188);
                Font letra_comunicado = FontFactory.GetFont("Arial", 12F, Font.BOLD);

                float[] columnWidths = { 0.6f, 0.1f, 0.5f, 0.7f, 0.1f, 1, 1 };
                PdfPTable datos = new PdfPTable(columnWidths);
                datos.WidthPercentage = 100f;
                datos.DefaultCell.UseAscender = true;
                datos.DefaultCell.UseDescender = true;
                datos.SpacingAfter = 5;
                LineDash solid = new SolidLine();
                solid.setLineaWidth(0.5f);

                Font letra_bold = FontFactory.GetFont("Arial", 9F, Font.BOLD);
                Font letra_normal = FontFactory.GetFont("Arial", 7F, Font.NORMAL);
                Font letra_normal_b = FontFactory.GetFont("Arial", 8F, Font.BOLD);
                Font letra_normal_p = FontFactory.GetFont("Arial", 6F, Font.NORMAL);
                Font letra_anulacion = FontFactory.GetFont("Arial", 12F, Font.BOLD);
                Font letra_notas = FontFactory.GetFont("Arial", 7F, Font.NORMAL);
                Font font_texto_firma = FontFactory.GetFont("Arial", 10F, Font.NORMAL);
                Font font_texto_firma_negrita = FontFactory.GetFont("Arial", 10F, Font.BOLD);

                LineSeparator ls = new LineSeparator(0.05f, 100f, BaseColor.BLACK, 1, 1); // Adjust thickness and width as needed
                document.Add(ls);

                PdfPCell cell_x = new PdfPCell(new Phrase("IDENTIFICACIÓN PERSONAL", letra_bold));
                cell_x.Border = PdfPCell.NO_BORDER;
                cell_x.Colspan = 6;
                cell_x.VerticalAlignment = Element.ALIGN_TOP;
                cell_x.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_x.CellEvent = new CustomBorder(null, null, null, null);
                datos.AddCell(cell_x);

                cell_x = new PdfPCell(new Phrase("", letra_normal));
                cell_x.Border = PdfPCell.NO_BORDER;
                cell_x.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_x.CellEvent = new CustomBorder(null, null, null, null);
                datos.AddCell(cell_x);

                PdfPCell cell = new PdfPCell(new Phrase(cabecera.ASOAPENOMDNI, letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.Colspan = 6;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                datos.AddCell(cell);

                if (cabecera.FOTO == null)
                {
                    cell = new PdfPCell();
                }
                else
                {
                    Image image = Image.GetInstance(cabecera.FOTO);
                    image.ScaleToFit(90, 100);
                    cell = new PdfPCell(image);
                }

                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.Rowspan = 8;
                datos.AddCell(cell);
                //--
                cell = new PdfPCell(new Phrase("D.N.I.", letra_normal_b));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(cabecera.ASODNI, letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("TELÉFONO", letra_normal_b));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(cabecera.ASOTELF1, letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                datos.AddCell(cell);


                //--
                cell = new PdfPCell(new Phrase(cabecera.ASODIR, letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.Colspan = 6;
                datos.AddCell(cell);


                cell = new PdfPCell(new Phrase(cabecera.DPTODES + "/" + cabecera.CIUDDES + "/" + cabecera.ZIPDES, letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.Colspan = 6;
                datos.AddCell(cell);
                //--
                cell = new PdfPCell(new Phrase("IDENTIFICACIÓN LABORAL", letra_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.Colspan = 6;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                datos.AddCell(cell);


                //--
                cell = new PdfPCell(new Phrase("CÓDIGO MODULAR", letra_normal_b));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(cabecera.ASOCODMOD, letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("REGIMEN DE PENSIÓN", letra_normal_b));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(cabecera.REGPENABR, letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                datos.AddCell(cell);

                //--
                cell = new PdfPCell(new Phrase("C.E.", letra_normal_b));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(cabecera.ASODESLAB, letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.Colspan = 4;
                datos.AddCell(cell);

                //--
                cell = new PdfPCell(new Phrase("U.S.E.", letra_normal_b));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(cabecera.USENOM, letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.Colspan = 4;
                datos.AddCell(cell);
                //--
                cell = new PdfPCell(new Phrase(cabecera.DPTODES + "/" + cabecera.CIUDDES + "/" + cabecera.ZIPDES, letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.Colspan = 6;
                datos.AddCell(cell);


                cell = new PdfPCell(new Phrase("", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                datos.AddCell(cell);

                document.Add(datos);
                //--

                float[] widths_calculo = { 0f, 1f, 0.1f, 1.3f, 0.2f, 1.4f, 0.1f, 0.8f, 0.08f };
                PdfPTable calculo = null;

                calculo = new PdfPTable(widths_calculo);
                calculo.WidthPercentage = 100f;
                calculo.DefaultCell.UseAscender = true;
                calculo.DefaultCell.UseDescender = true;
                calculo.SpacingAfter = 10;

                //--
                PdfPCell cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                calculo.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("DATOS GENERALES PARA EL CÁLCULO DE BENEFICIO", letra_normal_b));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.Colspan = 8;
                cell_s.CellEvent = new CustomBorder(solid, solid, solid, null);
                calculo.AddCell(cell_s);

                //--
                cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                calculo.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("FECHA DE NOMBRAMIENTO", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.CellEvent = new CustomBorder(solid, null, null, null);
                calculo.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase(":", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                calculo.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase(cabecera.ASOFRESNOM, letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                calculo.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                calculo.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("RESOLUCIÓN DE NOMBRAMIENTO", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                calculo.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase(":", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                calculo.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase(cabecera.ASORESNOM, letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.Colspan = 2;
                cell_s.CellEvent = new CustomBorder(null, solid, null, null);
                calculo.AddCell(cell_s);

                //--
                cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.Padding = 2;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                calculo.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("FECHA DE CESE", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.Padding = 2;
                cell_s.CellEvent = new CustomBorder(solid, null, null, null);
                calculo.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase(":", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.Padding = 2;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                calculo.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase(cabecera.ASOFRESCESE, letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.Padding = 2;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                calculo.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.Padding = 2;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                calculo.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("RESOLUCIÓN DE CESE", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.Padding = 2;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                calculo.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase(":", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.Padding = 2;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                calculo.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase(cabecera.ASORESCESE, letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.Padding = 2;
                cell_s.Colspan = 2;
                cell_s.CellEvent = new CustomBorder(null, solid, null, null);
                calculo.AddCell(cell_s);

                //--
                cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.Padding = 2;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                calculo.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("TOTAL AÑOS APORTADOS", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.PaddingBottom = 4;
                cell_s.CellEvent = new CustomBorder(solid, null, null, solid);
                calculo.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase(":", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.PaddingBottom = 4;
                cell_s.CellEvent = new CustomBorder(null, null, null, solid);
                calculo.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase(cabecera.PVSLTAAP, letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.PaddingBottom = 4;
                cell_s.CellEvent = new CustomBorder(null, null, null, solid);
                calculo.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.PaddingBottom = 4;
                cell_s.CellEvent = new CustomBorder(null, null, null, solid);
                calculo.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("ÚLTIMA APORTACIÓN", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.PaddingBottom = 4;
                cell_s.CellEvent = new CustomBorder(null, null, null, solid);
                calculo.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase(":", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.PaddingBottom = 4;
                cell_s.CellEvent = new CustomBorder(null, null, null, solid);
                calculo.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase(cabecera.PVSLULAP, letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.Colspan = 2;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.PaddingBottom = 4;

                cell_s.CellEvent = new CustomBorder(null, solid, null, solid);
                calculo.AddCell(cell_s);


                document.Add(calculo);

                //--detalle beneficio

                float[] widths_detallebene = { 0f, 0.63f, 0.4f, 0.15f, 0.18f };
                PdfPTable detBeneficio = null;

                detBeneficio = new PdfPTable(widths_detallebene);
                detBeneficio.WidthPercentage = 100f;
                detBeneficio.DefaultCell.UseAscender = true;
                detBeneficio.DefaultCell.UseDescender = true;
                detBeneficio.SpacingAfter = 10;

                //--
                PdfPCell cell_db = new PdfPCell(new Phrase("", letra_normal));
                cell_db.Border = PdfPCell.NO_BORDER;
                cell_db.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_db.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_db.CellEvent = new CustomBorder(null, null, null, null);
                detBeneficio.AddCell(cell_db);

                cell_db = new PdfPCell(new Phrase("DETALLE DEL CÁLCULO DE BENEFICIO", letra_normal_b));
                cell_db.Border = PdfPCell.NO_BORDER;
                cell_db.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_db.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_db.Colspan = 4;
                cell_db.CellEvent = new CustomBorder(solid, solid, solid, null);
                detBeneficio.AddCell(cell_db);

                if (detallesBeneficio.Count < 0)
                {

                    cell = new PdfPCell(new Phrase("", letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.PaddingRight = 1;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    detBeneficio.AddCell(cell);

                    cell = new PdfPCell(new Phrase("No existen conceptos por beneficios", letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.PaddingRight = 1;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(solid, null, null, null);
                    detBeneficio.AddCell(cell);

                    cell = new PdfPCell(new Phrase("", letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    detBeneficio.AddCell(cell);

                    cell = new PdfPCell(new Phrase("", letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    detBeneficio.AddCell(cell);

                    cell = new PdfPCell(new Phrase("", letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, solid, null, null);
                    detBeneficio.AddCell(cell);

                }

                for (int i = 0; i < detallesBeneficio.Count; i++)
                {
                    LiquidacionDetalleBeneficio obj = detallesBeneficio[i];
                    string descripcion = obj.DESCR;
                    string monto = string.Format("{0:#,##0.00}", obj.MONTO);


                    cell = new PdfPCell(new Phrase("", letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.PaddingRight = 1;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    detBeneficio.AddCell(cell);

                    cell = new PdfPCell(new Phrase(descripcion, letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.PaddingRight = 1;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(solid, null, null, null);
                    detBeneficio.AddCell(cell);

                    cell = new PdfPCell(new Phrase("", letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    detBeneficio.AddCell(cell);



                    cell = new PdfPCell(new Phrase(monto, letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.PaddingTop = 0;
                    if (obj.TIPDES.Equals("TC"))
                    {
                        cell.CellEvent = new CustomBorder(null, null, solid, null);
                    }
                    else
                    {
                        cell.CellEvent = new CustomBorder(null, null, null, null);
                    }

                    detBeneficio.AddCell(cell);

                    cell = new PdfPCell(new Phrase("", letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, solid, null, null);
                    detBeneficio.AddCell(cell);
                }

                cell = new PdfPCell(new Phrase("", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.PaddingBottom = 4;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                detBeneficio.AddCell(cell);

                cell = new PdfPCell(new Phrase("", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.PaddingBottom = 4;
                cell.CellEvent = new CustomBorder(solid, null, null, solid);
                detBeneficio.AddCell(cell);

                cell = new PdfPCell(new Phrase("TOTAL BENEFICIO ASIGNADO", letra_normal_b));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.PaddingBottom = 4;
                cell.CellEvent = new CustomBorder(null, null, null, solid);
                detBeneficio.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", letra_normal_b));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.PaddingBottom = 4;
                cell.CellEvent = new CustomBorder(null, null, null, solid);
                detBeneficio.AddCell(cell);


                cell = new PdfPCell(new Phrase("S/ "+string.Format("{0:#,##0.00}", cabecera.MONLIQBEN), letra_normal_b));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.PaddingBottom = 4;
                cell.CellEvent = new CustomBorder(null, solid, null, solid);
                detBeneficio.AddCell(cell);

                document.Add(detBeneficio);

                //--Devoluciones

                float[] widths_detalledevol = { 0f, 0.63f, 0.4f, 0.15f, 0.13f };
                PdfPTable detDevolucion = null;

                detDevolucion = new PdfPTable(widths_detalledevol);
                detDevolucion.WidthPercentage = 100f;
                detDevolucion.DefaultCell.UseAscender = true;
                detDevolucion.DefaultCell.UseDescender = true;
                detDevolucion.SpacingAfter = 2;
                detDevolucion.SpacingAfter = 10;

                //--
                PdfPCell cell_dev = new PdfPCell(new Phrase("", letra_normal));
                cell_dev.Border = PdfPCell.NO_BORDER;
                cell_dev.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_dev.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_dev.CellEvent = new CustomBorder(null, null, null, null);
                detDevolucion.AddCell(cell_dev);

                cell_dev = new PdfPCell(new Phrase("DETALLE DE DEVOLUCIONES", letra_normal_b));
                cell_dev.Border = PdfPCell.NO_BORDER;
                cell_dev.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_dev.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_dev.Colspan = 6;
                cell_dev.CellEvent = new CustomBorder(solid, solid, solid, null);
                detDevolucion.AddCell(cell_dev);

                if (detallesDevolucion.Count < 1)
                {
                    cell = new PdfPCell(new Phrase("", letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.PaddingRight = 1;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    detDevolucion.AddCell(cell);

                    cell = new PdfPCell(new Phrase("No existen conceptos por devolución", letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.PaddingRight = 1;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(solid, null, null, null);
                    detDevolucion.AddCell(cell);

                    cell = new PdfPCell(new Phrase("", letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    detDevolucion.AddCell(cell);

                    cell = new PdfPCell(new Phrase("", letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    detDevolucion.AddCell(cell);

                    cell = new PdfPCell(new Phrase("", letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, solid, null, null);
                    detDevolucion.AddCell(cell);


                }

                for (int i = 0; i < detallesDevolucion.Count; i++)
                {
                    LiquidacionDetalleDevolucion obj = detallesDevolucion[i];
                    string descripcion = obj.PVSLCONCE;
                    string monto = string.Format("{0:#,##0.00}", obj.PVSLMONTO);


                    cell = new PdfPCell(new Phrase("", letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.PaddingRight = 1;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    detDevolucion.AddCell(cell);

                    cell = new PdfPCell(new Phrase(descripcion, letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.PaddingRight = 1;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(solid, null, null, null);
                    detDevolucion.AddCell(cell);

                    cell = new PdfPCell(new Phrase("", letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    detDevolucion.AddCell(cell);

                    cell = new PdfPCell(new Phrase(monto, letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    detDevolucion.AddCell(cell);

                    cell = new PdfPCell(new Phrase("", letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, solid, null, null);
                    detDevolucion.AddCell(cell);
                }

                cell = new PdfPCell(new Phrase("", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.PaddingBottom = 4;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                detDevolucion.AddCell(cell);

                cell = new PdfPCell(new Phrase("", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.PaddingBottom = 4;
                cell.CellEvent = new CustomBorder(solid, null, null, solid);
                detDevolucion.AddCell(cell);

                cell = new PdfPCell(new Phrase("TOTAL DEVOLUCIONES", letra_normal_b));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.PaddingBottom = 4;
                cell.CellEvent = new CustomBorder(null, null, null, solid);
                detDevolucion.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", letra_normal_b));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.CellEvent = new CustomBorder(null, null, null, solid);
                detDevolucion.AddCell(cell);


                cell = new PdfPCell(new Phrase("S/ " + string.Format("{0:#,##0.00}", cabecera.MONDEV), letra_normal_b));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.PaddingBottom = 4;
                cell.CellEvent = new CustomBorder(null, solid, null, solid);
                detDevolucion.AddCell(cell);


                document.Add(detDevolucion);


                //--Descuentos

                float[] widths_detalledescuento = { 0f, 0.63f, 0.4f, 0.15f, 0.17f };
                PdfPTable detDescuento = null;

                detDescuento = new PdfPTable(widths_detalledescuento);
                detDescuento.WidthPercentage = 100f;
                detDescuento.DefaultCell.UseAscender = true;
                detDescuento.DefaultCell.UseDescender = true;
                detDescuento.SpacingAfter = 10;

                //--
                PdfPCell cell_des = new PdfPCell(new Phrase("", letra_normal));
                cell_des.Border = PdfPCell.NO_BORDER;
                cell_des.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_des.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_des.CellEvent = new CustomBorder(null, null, null, null);
                detDescuento.AddCell(cell_des);

                cell_dev = new PdfPCell(new Phrase("DETALLE DEL CÁLCULO DE DESCUENTOS", letra_normal_b));
                cell_dev.Border = PdfPCell.NO_BORDER;
                cell_dev.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_dev.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_dev.Colspan = 5;
                cell_dev.CellEvent = new CustomBorder(solid, solid, solid, null);
                detDescuento.AddCell(cell_dev);

                if (detallesdecuento.Count < 1) {
                    cell = new PdfPCell(new Phrase("", letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.PaddingRight = 1;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    detDescuento.AddCell(cell);

                    cell = new PdfPCell(new Phrase("No existen conceptos por descuentos", letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.PaddingRight = 1;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(solid, null, null, null);
                    detDescuento.AddCell(cell);

                    cell = new PdfPCell(new Phrase("", letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    detDescuento.AddCell(cell);

                    cell = new PdfPCell(new Phrase("", letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    detDescuento.AddCell(cell);

                    cell = new PdfPCell(new Phrase("", letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, solid, null, null);
                    detDescuento.AddCell(cell);
                }

                for (int i = 0; i < detallesdecuento.Count; i++)
                {
                    LiquidacionDetalleDescuentos obj = detallesdecuento[i];
                    string descripcion = obj.PVSLCONCE;
                    string monto = string.Format("{0:#,##0.00}", obj.PVSLMONTO);


                    cell = new PdfPCell(new Phrase("", letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.PaddingRight = 1;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    detDescuento.AddCell(cell);

                    cell = new PdfPCell(new Phrase(descripcion, letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.PaddingRight = 1;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(solid, null, null, null);
                    detDescuento.AddCell(cell);

                    cell = new PdfPCell(new Phrase("", letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    detDescuento.AddCell(cell);

                    cell = new PdfPCell(new Phrase(monto, letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    detDescuento.AddCell(cell);

                    cell = new PdfPCell(new Phrase("", letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, solid, null, null);
                    detDescuento.AddCell(cell);
                }

                cell = new PdfPCell(new Phrase("", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.PaddingBottom = 4;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                detDescuento.AddCell(cell);

                cell = new PdfPCell(new Phrase("", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.PaddingBottom = 4;
                cell.CellEvent = new CustomBorder(solid, null, null, solid);
                detDescuento.AddCell(cell);

                cell = new PdfPCell(new Phrase("TOTAL DESCUENTOS", letra_normal_b));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.PaddingBottom = 4;
                cell.CellEvent = new CustomBorder(null, null, null, solid);
                detDescuento.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", letra_normal_b));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.PaddingBottom = 4;
                cell.CellEvent = new CustomBorder(null, null, null, solid);
                detDescuento.AddCell(cell);


                cell = new PdfPCell(new Phrase("S/ " + string.Format("{0:#,##0.00}", cabecera.MONDES), letra_normal_b));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.PaddingBottom = 4;
                cell.CellEvent = new CustomBorder(null, solid, null, solid);
                detDescuento.AddCell(cell);

                document.Add(detDescuento);


                //--Saldo Beneficio

                float[] widths_saldoBen = { 0f, 0.63f, 0.4f, 0.15f, 0.12f };
                PdfPTable saldoBeneficio = null;

                saldoBeneficio = new PdfPTable(widths_saldoBen);
                saldoBeneficio.WidthPercentage = 100f;
                saldoBeneficio.DefaultCell.UseAscender = true;
                saldoBeneficio.DefaultCell.UseDescender = true;
                saldoBeneficio.SpacingAfter = 10;

                //--
                PdfPCell cell_saldo = new PdfPCell(new Phrase("", letra_normal));
                cell_saldo.Border = PdfPCell.NO_BORDER;
                cell_saldo.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_saldo.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_saldo.CellEvent = new CustomBorder(null, null, null, null);
                saldoBeneficio.AddCell(cell_saldo);

                cell_saldo = new PdfPCell(new Phrase("SALDO DISPONIBLE DEL BENEFICIO", letra_normal_b));
                cell_saldo.Border = PdfPCell.NO_BORDER;
                cell_saldo.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_saldo.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_saldo.Colspan = 5;
                cell_saldo.CellEvent = new CustomBorder(solid, solid, solid, null);
                saldoBeneficio.AddCell(cell_saldo);

                
                cell = new PdfPCell(new Phrase("", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.PaddingBottom = 4;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                saldoBeneficio.AddCell(cell);

                cell = new PdfPCell(new Phrase("", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.PaddingBottom = 4;
                cell.CellEvent = new CustomBorder(solid, null, null, solid);
                saldoBeneficio.AddCell(cell);

                cell = new PdfPCell(new Phrase("SALDO DISPONIBLE DEL BENEFICIO", letra_normal_b));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.PaddingBottom = 4;
                cell.CellEvent = new CustomBorder(null, null, null, solid);
                saldoBeneficio.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", letra_normal_b));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.PaddingBottom = 4;
                cell.CellEvent = new CustomBorder(null, null, null, solid);
                saldoBeneficio.AddCell(cell);
                
                cell = new PdfPCell(new Phrase("S/ " + string.Format("{0:#,##0.00}", cabecera.MONPAG), letra_normal_b));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.PaddingBottom = 4;
                cell.CellEvent = new CustomBorder(null, solid, null, solid);
                saldoBeneficio.AddCell(cell);

                document.Add(saldoBeneficio);


                //--Forma pago

                float[] widths_pago = { 0f, 1.13f, 0.22f, 0.15f, 0.15f };
                PdfPTable detpago = null;

                detpago = new PdfPTable(widths_pago);
                detpago.WidthPercentage = 100f;
                detpago.DefaultCell.UseAscender = true;
                detpago.DefaultCell.UseDescender = true;
                detpago.SpacingAfter = 10;

                //--
                PdfPCell cell_pago = new PdfPCell(new Phrase("", letra_normal));
                cell_pago.Border = PdfPCell.NO_BORDER;
                cell_pago.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_pago.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_pago.CellEvent = new CustomBorder(null, null, null, null);
                detpago.AddCell(cell_pago);

                cell_pago = new PdfPCell(new Phrase("FORMA PAGO", letra_normal_b));
                cell_pago.Border = PdfPCell.NO_BORDER;
                cell_pago.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_pago.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_pago.Colspan = 5;
                cell_pago.CellEvent = new CustomBorder(solid, solid, solid, null);
                detpago.AddCell(cell_pago);

                for (int i = 0; i < detallesFormaPago.Count; i++)
                {
                    LiquidacionDetalleFormaPago obj = detallesFormaPago[i];
                    string descripcion = obj.DESCR;
                    string monto = string.Format("{0:#,##0.00}", obj.PVSLMONTO);


                    cell = new PdfPCell(new Phrase("", letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.PaddingRight = 1;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    detpago.AddCell(cell);

                    cell = new PdfPCell(new Phrase(descripcion, letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.PaddingRight = 1;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(solid, null, null, null);
                    detpago.AddCell(cell);

                    cell = new PdfPCell(new Phrase("", letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    detpago.AddCell(cell);

                    if (monto.Equals("0.00"))
                    {
                        cell = new PdfPCell(new Phrase("", letra_normal));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.VerticalAlignment = Element.ALIGN_TOP;
                        cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                        cell.PaddingTop = 0;
                        cell.CellEvent = new CustomBorder(null, null, null, null);
                        detpago.AddCell(cell);
                    }
                    else
                    {
                        cell = new PdfPCell(new Phrase(monto, letra_normal));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.VerticalAlignment = Element.ALIGN_TOP;
                        cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                        cell.PaddingTop = 0;
                        cell.CellEvent = new CustomBorder(null, null, null, null);
                        detpago.AddCell(cell);
                    }

                    cell = new PdfPCell(new Phrase("", letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, solid, null, null);
                    detpago.AddCell(cell);
                }

                cell = new PdfPCell(new Phrase("", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.PaddingBottom = 4;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                detpago.AddCell(cell);

                cell = new PdfPCell(new Phrase("", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.PaddingBottom = 4;
                cell.CellEvent = new CustomBorder(solid, null, null, solid);
                detpago.AddCell(cell);

                cell = new PdfPCell(new Phrase("TOTAL PAGADO", letra_normal_b));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.PaddingBottom = 4;
                cell.CellEvent = new CustomBorder(null, null, null, solid);
                detpago.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", letra_normal_b));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.PaddingBottom = 4;
                cell.CellEvent = new CustomBorder(null, null, null, solid);
                detpago.AddCell(cell);


                cell = new PdfPCell(new Phrase("S/ " + string.Format("{0:#,##0.00}", cabecera.MONPAG), letra_normal_b));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.PaddingBottom = 4;
                cell.CellEvent = new CustomBorder(null, solid, null, solid);
                detpago.AddCell(cell);               

                document.Add(detpago);

                //--JUDICIAL

                float[] widths_detalljudicial= { 0f, 0.63f, 0.4f, 0.15f, 0.15f };
                PdfPTable detJodicial = null;

                detJodicial = new PdfPTable(widths_detalljudicial);
                detJodicial.WidthPercentage = 100f;
                detJodicial.DefaultCell.UseAscender = true;
                detJodicial.DefaultCell.UseDescender = true;
                detJodicial.SpacingAfter = 10;

                //--
                PdfPCell cell_jud = new PdfPCell(new Phrase("", letra_normal));
                cell_jud.Border = PdfPCell.NO_BORDER;
                cell_jud.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_jud.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_jud.CellEvent = new CustomBorder(null, null, null, null);
                detJodicial.AddCell(cell_jud);

                cell_jud = new PdfPCell(new Phrase("DETALLE DE RETENCIONES JUDICIALES", letra_normal_b));
                cell_jud.Border = PdfPCell.NO_BORDER;
                cell_jud.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_jud.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_jud.Colspan = 5;
                cell_jud.CellEvent = new CustomBorder(solid, solid, solid, null);
                detJodicial.AddCell(cell_jud);

                if (detallesJudicial.Count > 0)
                {
                    if (detallesJudicial.Count < 1)
                    {
                        cell = new PdfPCell(new Phrase("", letra_normal));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.VerticalAlignment = Element.ALIGN_TOP;
                        cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                        cell.PaddingRight = 1;
                        cell.PaddingTop = 0;
                        cell.CellEvent = new CustomBorder(null, null, null, null);
                        detJodicial.AddCell(cell);

                        cell = new PdfPCell(new Phrase("No existen conceptos por retenciones judiciales", letra_normal));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.VerticalAlignment = Element.ALIGN_TOP;
                        cell.HorizontalAlignment = Element.ALIGN_LEFT;
                        cell.PaddingRight = 1;
                        cell.PaddingTop = 0;
                        cell.CellEvent = new CustomBorder(solid, null, null, null);
                        detJodicial.AddCell(cell);

                        cell = new PdfPCell(new Phrase("", letra_normal));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.VerticalAlignment = Element.ALIGN_TOP;
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.PaddingTop = 0;
                        cell.CellEvent = new CustomBorder(null, null, null, null);
                        detJodicial.AddCell(cell);

                        cell = new PdfPCell(new Phrase("", letra_normal));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.VerticalAlignment = Element.ALIGN_TOP;
                        cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                        cell.PaddingTop = 0;
                        cell.CellEvent = new CustomBorder(null, null, null, null);
                        detJodicial.AddCell(cell);

                        cell = new PdfPCell(new Phrase("", letra_normal));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.VerticalAlignment = Element.ALIGN_TOP;
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.PaddingTop = 0;
                        cell.CellEvent = new CustomBorder(null, solid, null, null);
                        detJodicial.AddCell(cell);
                    }

                    for (int i = 0; i < detallesJudicial.Count; i++)
                    {
                        LiquidacionDetalleRetJudicial obj = detallesJudicial[i];
                        string descripcion = obj.PVSLCONCE;
                        string monto = string.Format("{0:#,##0.00}", obj.PVSLMONTO);


                        cell = new PdfPCell(new Phrase("", letra_normal));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.VerticalAlignment = Element.ALIGN_TOP;
                        cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                        cell.PaddingRight = 1;
                        cell.PaddingTop = 0;
                        cell.CellEvent = new CustomBorder(null, null, null, null);
                        detJodicial.AddCell(cell);

                        cell = new PdfPCell(new Phrase(descripcion, letra_normal));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.VerticalAlignment = Element.ALIGN_TOP;
                        cell.HorizontalAlignment = Element.ALIGN_LEFT;
                        cell.PaddingRight = 1;
                        cell.PaddingTop = 0;
                        cell.CellEvent = new CustomBorder(solid, null, null, null);
                        detJodicial.AddCell(cell);

                        cell = new PdfPCell(new Phrase("", letra_normal));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.VerticalAlignment = Element.ALIGN_TOP;
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.PaddingTop = 0;
                        cell.CellEvent = new CustomBorder(null, null, null, null);
                        detJodicial.AddCell(cell);

                        cell = new PdfPCell(new Phrase(monto, letra_normal));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.VerticalAlignment = Element.ALIGN_TOP;
                        cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                        cell.PaddingTop = 0;
                        cell.CellEvent = new CustomBorder(null, null, null, null);
                        detJodicial.AddCell(cell);

                        cell = new PdfPCell(new Phrase("", letra_normal));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.VerticalAlignment = Element.ALIGN_TOP;
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.PaddingTop = 0;
                        cell.CellEvent = new CustomBorder(null, solid, null, null);
                        detJodicial.AddCell(cell);
                    }

                    cell = new PdfPCell(new Phrase("", letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    detJodicial.AddCell(cell);

                    cell = new PdfPCell(new Phrase("", letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.CellEvent = new CustomBorder(solid, null, null, solid);
                    detJodicial.AddCell(cell);

                    if (cabecera.TOTRETJUD != null && cabecera.TOTRETJUD > 0)
                    {
                        cell = new PdfPCell(new Phrase("TOTAL RETENCIONES", letra_normal_b));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.VerticalAlignment = Element.ALIGN_TOP;
                        cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                        cell.CellEvent = new CustomBorder(null, null, null, solid);
                        detJodicial.AddCell(cell);

                        cell = new PdfPCell(new Phrase(" ", letra_normal_b));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.VerticalAlignment = Element.ALIGN_TOP;
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.CellEvent = new CustomBorder(null, null, null, solid);
                        detJodicial.AddCell(cell);


                        cell = new PdfPCell(new Phrase("S/ " + string.Format("{0:#,##0.00}", cabecera.TOTRETJUD), letra_normal_b));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.VerticalAlignment = Element.ALIGN_TOP;
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.CellEvent = new CustomBorder(null, solid, null, solid);
                        detJodicial.AddCell(cell);
                    }
                    else
                    {
                        cell = new PdfPCell(new Phrase(" ", letra_normal));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                        cell.HorizontalAlignment = Element.ALIGN_LEFT;
                        cell.CellEvent = new CustomBorder(null, null, null, solid);
                        detJodicial.AddCell(cell);

                        cell = new PdfPCell(new Phrase(" ", letra_normal));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                        cell.HorizontalAlignment = Element.ALIGN_LEFT;
                        cell.Colspan = 5;
                        cell.CellEvent = new CustomBorder(null, solid, null, solid);
                        detJodicial.AddCell(cell);
                    }

                    document.Add(detJodicial);

                }

                //--OBSERVACIONES

                float[] widths_OBSER = { 0f, 1.5f, 0.15f, 0.1f, 0.15f };
                PdfPTable detobser = null;

                detobser = new PdfPTable(widths_OBSER);
                detobser.WidthPercentage = 100f;
                detobser.DefaultCell.UseAscender = true;
                detobser.DefaultCell.UseDescender = true;
                detobser.SpacingAfter = 10;

                //--
                PdfPCell cell_ob = new PdfPCell(new Phrase("", letra_normal));
                cell_ob.Border = PdfPCell.NO_BORDER;
                cell_ob.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_ob.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_ob.CellEvent = new CustomBorder(null, null, null, null);
                detobser.AddCell(cell_ob);

                cell_ob = new PdfPCell(new Phrase("OBSERVACIONES", letra_normal_b));
                cell_ob.Border = PdfPCell.NO_BORDER;
                cell_ob.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_ob.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_ob.Colspan = 4;
                cell_ob.CellEvent = new CustomBorder(solid, solid, solid, null);
                detobser.AddCell(cell_ob);

                for (int i = 0; i < detallesObservacion.Count; i++)
                {
                    LiquidacionDetalleObservacion obj = detallesObservacion[i];
                    string descripcion = obj.PVSLCONCE;
                    string monto = string.Format("{0:#,##0.00}",obj.PVSLMONTO);


                    cell = new PdfPCell(new Phrase("", letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.PaddingRight = 1;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    detobser.AddCell(cell);

                    cell = new PdfPCell(new Phrase(descripcion, letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.PaddingRight = 1;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(solid, null, null, null);
                    detobser.AddCell(cell);

                    cell = new PdfPCell(new Phrase("", letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    detobser.AddCell(cell);

                    cell = new PdfPCell(new Phrase(" ", letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    detobser.AddCell(cell);

                    cell = new PdfPCell(new Phrase(monto, letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, solid, null, null);
                    detobser.AddCell(cell);
                }

                cell = new PdfPCell(new Phrase(" ", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.FixedHeight = 5;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                detobser.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.Colspan = 4;
                cell.FixedHeight = 5;
                cell.CellEvent = new CustomBorder(solid, solid, null, solid);
                detobser.AddCell(cell);

                document.Add(detobser);


                //---              

                float[] widths_firma = {0,0.1f, 1, 0.1f ,1, 0.1f ,1, 0.1f };
                PdfPTable detfirma = null;

                detfirma = new PdfPTable(widths_firma);
                detfirma.WidthPercentage = 100f;
                detfirma.DefaultCell.UseAscender = true;
                detfirma.DefaultCell.UseDescender = true;
                detfirma.SpacingAfter = 5;

                PdfPCell cell_fir = new PdfPCell(new Phrase("V.B. DE LA OFICINA", letra_normal));
                cell_fir.Border = PdfPCell.NO_BORDER;
                cell_fir.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell_fir.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_fir.Colspan = 8;
                cell_fir.CellEvent = new CustomBorder(null, null, null, null);
                detfirma.AddCell(cell_fir);

                cell_fir = new PdfPCell(new Phrase("", letra_normal));
                cell_fir.Border = PdfPCell.NO_BORDER;
                cell_fir.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell_fir.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_fir.CellEvent = new CustomBorder(null, null, null, null);
                detfirma.AddCell(cell_fir);

                cell_fir = new PdfPCell(new Phrase("", letra_normal));
                cell_fir.Border = PdfPCell.NO_BORDER;
                cell_fir.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell_fir.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_fir.FixedHeight = 90;
                cell_fir.CellEvent = new CustomBorder(solid, null, solid, null);
                detfirma.AddCell(cell_fir);

                cell_fir = new PdfPCell(new Phrase("", letra_normal));
                cell_fir.Border = PdfPCell.NO_BORDER;
                cell_fir.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell_fir.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_fir.CellEvent = new CustomBorder(null, null, solid, null);
                detfirma.AddCell(cell_fir);

                cell_fir = new PdfPCell(new Phrase("", letra_normal));
                cell_fir.Border = PdfPCell.NO_BORDER;
                cell_fir.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell_fir.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_fir.CellEvent = new CustomBorder(null, null, solid, null);
                detfirma.AddCell(cell_fir);

                cell_fir = new PdfPCell(new Phrase("", letra_normal));
                cell_fir.Border = PdfPCell.NO_BORDER;
                cell_fir.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell_fir.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_fir.CellEvent = new CustomBorder(null, null, solid, null);
                detfirma.AddCell(cell_fir);

                cell_fir = new PdfPCell(new Phrase(" ", letra_normal));
                cell_fir.Border = PdfPCell.NO_BORDER;
                cell_fir.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell_fir.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_fir.CellEvent = new CustomBorder(null, null, solid, null);
                detfirma.AddCell(cell_fir);

                Image imageS = Image.GetInstance(cabecera.SELLO);
                imageS.ScaleToFit(90, 90);

                cell_fir = new PdfPCell(imageS);
                cell_fir.Border = PdfPCell.NO_BORDER;
                cell_fir.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell_fir.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_fir.CellEvent = new CustomBorder(null, null, solid, null);
                detfirma.AddCell(cell_fir);

                cell_fir = new PdfPCell(new Phrase("", letra_normal));
                cell_fir.Border = PdfPCell.NO_BORDER;
                cell_fir.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell_fir.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_fir.CellEvent = new CustomBorder(null, solid, solid, null);
                detfirma.AddCell(cell_fir);

                //--
                cell_fir = new PdfPCell(new Phrase("", letra_normal));
                cell_fir.Border = PdfPCell.NO_BORDER;
                cell_fir.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell_fir.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_fir.CellEvent = new CustomBorder(null, null, null, null);
                detfirma.AddCell(cell_fir);

                cell_fir = new PdfPCell(new Phrase("", letra_normal));
                cell_fir.Border = PdfPCell.NO_BORDER;
                cell_fir.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell_fir.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_fir.CellEvent = new CustomBorder(solid, null, null, null);
                detfirma.AddCell(cell_fir);

                cell_fir = new PdfPCell(new Phrase("LIQUIDADO POR:", letra_normal));
                cell_fir.Border = PdfPCell.NO_BORDER;
                cell_fir.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell_fir.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_fir.CellEvent = new CustomBorder(null, null, solid, null);
                detfirma.AddCell(cell_fir);

                cell_fir = new PdfPCell(new Phrase("", letra_normal));
                cell_fir.Border = PdfPCell.NO_BORDER;
                cell_fir.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell_fir.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_fir.CellEvent = new CustomBorder(null, null, null, null);
                detfirma.AddCell(cell_fir);

                cell_fir = new PdfPCell(new Phrase("APROBADO POR:", letra_normal));
                cell_fir.Border = PdfPCell.NO_BORDER;
                cell_fir.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell_fir.HorizontalAlignment = Element.ALIGN_CENTER;    
                cell_fir.CellEvent = new CustomBorder(null, null, solid, null);
                detfirma.AddCell(cell_fir);

                cell_fir = new PdfPCell(new Phrase("", letra_normal));
                cell_fir.Border = PdfPCell.NO_BORDER;
                cell_fir.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell_fir.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_fir.CellEvent = new CustomBorder(null, null, null, null);
                detfirma.AddCell(cell_fir);

                cell_fir = new PdfPCell(new Phrase("JEFE DE PREVISIÓN SOCIAL", letra_normal));
                cell_fir.Border = PdfPCell.NO_BORDER;
                cell_fir.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell_fir.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_fir.CellEvent = new CustomBorder(null, null, solid, null);
                detfirma.AddCell(cell_fir);

                cell_fir = new PdfPCell(new Phrase("", letra_normal));
                cell_fir.Border = PdfPCell.NO_BORDER;
                cell_fir.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell_fir.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_fir.CellEvent = new CustomBorder(null, solid, null, null);
                detfirma.AddCell(cell_fir);

                //--
                cell_fir = new PdfPCell(new Phrase("", letra_normal));
                cell_fir.Border = PdfPCell.NO_BORDER;
                cell_fir.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell_fir.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_fir.CellEvent = new CustomBorder(null, null, null, null);
                detfirma.AddCell(cell_fir);

                cell_fir = new PdfPCell(new Phrase("", letra_normal));
                cell_fir.Border = PdfPCell.NO_BORDER;
                cell_fir.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell_fir.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_fir.CellEvent = new CustomBorder(solid, null, null, null);
                detfirma.AddCell(cell_fir);

                cell_fir = new PdfPCell(new Phrase(cabecera.LIQUIDADOPOR, letra_normal));
                cell_fir.Border = PdfPCell.NO_BORDER;
                cell_fir.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell_fir.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_fir.CellEvent = new CustomBorder(null, null, null, null);
                detfirma.AddCell(cell_fir);

                cell_fir = new PdfPCell(new Phrase("", letra_normal));
                cell_fir.Border = PdfPCell.NO_BORDER;
                cell_fir.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell_fir.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_fir.CellEvent = new CustomBorder(null, null, null, null);
                detfirma.AddCell(cell_fir);

                cell_fir = new PdfPCell(new Phrase(cabecera.APROBADOPOR, letra_normal));
                cell_fir.Border = PdfPCell.NO_BORDER;
                cell_fir.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell_fir.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_fir.CellEvent = new CustomBorder(null,null , null, null);
                detfirma.AddCell(cell_fir);

                cell_fir = new PdfPCell(new Phrase("", letra_normal));
                cell_fir.Border = PdfPCell.NO_BORDER;
                cell_fir.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell_fir.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_fir.CellEvent = new CustomBorder(null, null, null, null);
                detfirma.AddCell(cell_fir);

                cell_fir = new PdfPCell(new Phrase("", letra_normal));
                cell_fir.Border = PdfPCell.NO_BORDER;
                cell_fir.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell_fir.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_fir.CellEvent = new CustomBorder(null,null , null, null);
                detfirma.AddCell(cell_fir);

                cell_fir = new PdfPCell(new Phrase("", letra_normal));
                cell_fir.Border = PdfPCell.NO_BORDER;
                cell_fir.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell_fir.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_fir.CellEvent = new CustomBorder(null, solid, null, null);
                detfirma.AddCell(cell_fir);

                //--
                cell_fir = new PdfPCell(new Phrase("", letra_normal));
                cell_fir.Border = PdfPCell.NO_BORDER;
                cell_fir.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell_fir.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_fir.CellEvent = new CustomBorder(null, null, null, null);
                detfirma.AddCell(cell_fir);

                cell_fir = new PdfPCell(new Phrase(" ", letra_normal));
                cell_fir.Border = PdfPCell.NO_BORDER;
                cell_fir.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell_fir.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_fir.Colspan = 7;
                cell_fir.CellEvent = new CustomBorder(solid, solid, null, solid);
                detfirma.AddCell(cell_fir);
                document.Add(detfirma);

                Paragraph parrafoUsuario = new Paragraph("IMPRESO POR: "+ cabecera.USUNOM, letra_normal_p);
                parrafoUsuario.Alignment = Element.ALIGN_LEFT;
                document.Add(parrafoUsuario);

                Paragraph parrafofec = new Paragraph("Fecha y Hora de impresión: " + cabecera.FECIMPRE, letra_normal_p);
                parrafofec.Alignment = Element.ALIGN_LEFT;
                document.Add(parrafofec);

                if (cabecera.PVSESTLIQ.Equals("04") || cabecera.PVSESTLIQ.Equals("13")) {
                    Paragraph parrafoAnula = new Paragraph("LIQUIDACIÓN ANULADA POR: " + cabecera.USUNOM.ToUpper() + " EL " + cabecera.PVSFANUL, letra_anulacion);
                    parrafoAnula.Alignment = Element.ALIGN_CENTER;
                    document.Add(parrafoAnula);
                }

                document.Close();
            }
            catch ( Exception ex) {
                log.Info(ex.Message);
                if (document != null)
                    document.Close();
            }
            return arrayOutputStream_o;

        }
    }
}