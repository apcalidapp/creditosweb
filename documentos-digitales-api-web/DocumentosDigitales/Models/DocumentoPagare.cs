using iTextSharp.text;
using iTextSharp.text.pdf;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class DocumentoPagare
    {
        public MemoryStream crearPagarePdf(CreditoEntity credito, bool facial = false)
        {
            MemoryStream arrayOutputStream_o = new MemoryStream();
            Document document = new Document(PageSize.A4);
            try
            {

                LineDash solid = new SolidLine();
                solid.setLineaWidth(0.5f);

                DashedLine dashline = new DashedLine();
                dashline.setLineaWidth(0.5f);
                dashline.setColor(0, 96, 165);


                document.SetMargins(20, 20, 20, 20);
                PdfWriter writer = PdfWriter.GetInstance(document, arrayOutputStream_o);
                HeaderPAPageEvent pageEvent = new HeaderPAPageEvent();
                writer.PageEvent = pageEvent;
                document.Open();


                Font font_titulo = FontFactory.GetFont("Helvetica", 14F, Font.BOLD);
                Font font_texto = FontFactory.GetFont("Helvetica", 11F, Font.NORMAL);
                Font font_texto_bold = FontFactory.GetFont("Helvetica", 11F, Font.BOLD);
                Font font_texto_bold_italic = FontFactory.GetFont("Helvetica-Bold", 10F, Font.ITALIC);

                Font font_texto_firma = FontFactory.GetFont("Helvetica", 7F, Font.NORMAL);
                Font font_texto_firma_negrita = FontFactory.GetFont("Helvetica", 7F, Font.BOLD);

                String texto = "";
                Paragraph parrafo = new Paragraph("PAGARÉ", font_titulo);
                parrafo.Alignment = Element.ALIGN_CENTER;
                parrafo.SpacingAfter=10;
                document.Add(parrafo);



                float[] columnWidthGeneral = { 1,1 };
                PdfPTable table_general = new PdfPTable(columnWidthGeneral);
                table_general.WidthPercentage = 100;
                table_general.DefaultCell.UseAscender = true;
                table_general.DefaultCell.UseDescender = true;
                table_general.SpacingAfter = 5;


                PdfPCell cell = new PdfPCell(new Phrase("No llenar por el docente", font_texto_bold_italic));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.Colspan = 2;
                table_general.AddCell(cell);

                parrafo = new Paragraph("Importe : S/ _______________", font_texto);
                parrafo.Alignment = Element.ALIGN_RIGHT;
                parrafo.SpacingAfter = 10;

                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.CellEvent = new CustomBorder(dashline, dashline, dashline, null);
                cell.Colspan = 2;
                cell.PaddingTop = 10;
                cell.PaddingLeft = 10;
                cell.PaddingRight = 10;
                table_general.AddCell(cell);

                //document.Add(tablee);

                
                //document.Add(parrafo);

                float[] columnWidths_mensaje = { 1.5f, 0.2f, 3, 2, 0.2f, 3 };
                PdfPTable table = new PdfPTable(columnWidths_mensaje);
                table.WidthPercentage = 100f;
                table.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;
                table.SpacingAfter=10;

                // row 1
                cell = new PdfPCell(new Phrase("N° Pagaré", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(credito.CREDID, font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("Vencimiento", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(".......de..................del 20......", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                table.AddCell(cell);

                cell = new PdfPCell(table);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.CellEvent = new CustomBorder(dashline, dashline, null, null);
                cell.Colspan = 2;
                cell.PaddingLeft = 10;
                cell.PaddingRight = 10;
                table_general.AddCell(cell);

                //document.Add(table);

                texto = "";
                texto += "Por este pagaré prometo (temos) pagar incondicionalmente a la orden de Derrama Magisterial (RUC ";
                texto += "Nº 20136424867), en sus oficinas de esta ciudad o donde se presente este documento para su ";
                texto += "cobro al vencimiento al ....................................., la cantidad de .........................................\n.................................................................................................... soles, ";
                texto += "valor recibido de la institución a mi entera satisfacción mediante pago en efectivo y/o abono en la ";
                texto += "cuenta de ahorros Nº .................................... que mantengo a mi nombre en el Banco de la Nación, ";
                texto += "giro bancario, cheque de gerencia y/o por bienes o servicios recibidos.\n\n";
                texto += "El importe recibido devengará un interés mensual del ............. %, una tasa de fondo de ";
                texto += "desgravamen del ............. % y una comisión por gastos administrativos del ............ %, hasta la total ";
                texto += "cancelación del saldo adeudado. Estas tasas podrán ser reajustadas por Derrama Magisterial de ";
                texto += "acuerdo a las variaciones aprobadas, sin necesidad de aviso previo o confirmación posterior.\n\n";
                texto += "Es expresamente establecido que si no cumpliera con pagar este pagaré a su vencimiento, Derrama ";
                texto += "Magisterial podrá cobrar, además de los intereses compensatorios y la comisión establecida, ";
                texto += "intereses moratorios a las tasas fijadas por el BCR, desde la fecha de su vencimiento hasta su total ";
                texto += "cancelación.\n\n";
                texto += "Al amparo de lo dispuesto por el Artículo 1233 del Código Civil, el emitente declara que en la ";
                texto += "eventualidad de que el presente título se perjudicara por cualquier causa, tal hecho no extinguirá la ";
                texto += "obligación primitiva original. Asimismo acepto las renovaciones totales o parciales que se anoten en ";
                texto += "este documento, aun cuando no estén suscritas por mí.\n\n";
                texto += "Derrama Magisterial podrá iniciar las acciones notariales y judiciales donde lo tuviere por ";
                texto += "conveniente, para cuyo efecto renuncio el fuero del propio domicilio y me someto a los jueces y ";
                texto += "tribunales de ..................................................................................................................,";
                texto += "fijando mi domicilio en ...........................................................................................................................";
                parrafo = new Paragraph(texto, font_texto);
                parrafo.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo.Leading=14f;
                parrafo.SpacingAfter=20;

                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.CellEvent = new CustomBorder(dashline, dashline, null, null);
                cell.Colspan = 2;
                cell.PaddingLeft = 10;
                cell.PaddingRight = 10;
                table_general.AddCell(cell);

                float[] columnWidths = { 2, 0.2f, 4 };
                table = new PdfPTable(columnWidths);
                table.WidthPercentage=100;
                table.DefaultCell.UseAscender=true;
                table.DefaultCell.UseDescender=true;
                table.SpacingBefore=20;

                cell = new PdfPCell(new Phrase("Lugar y Fecha de Emisión", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(".........................................., .......... de ...................... del 20........", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("Apellidos y Nombres", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(credito.ASOAPENOM, font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("D.N.I.", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(credito.ASODNI, font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                table.AddCell(cell);


                cell = new PdfPCell(table);
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(dashline, dashline, null, dashline);
                cell.Colspan = 2;
                cell.PaddingLeft = 10;
                cell.PaddingRight = 10;
                cell.PaddingBottom = 10;
                table_general.AddCell(cell);

                document.Add(table_general);
                if (!facial)
                {
                    parrafo = new Paragraph("Firma y Huella Dactilar : ............................................", font_texto);
                    parrafo.Alignment = Element.ALIGN_RIGHT;
                    parrafo.Leading = 14f;
                    parrafo.SpacingBefore = 20;
                    parrafo.SpacingAfter = 20;
                    document.Add(parrafo);
                }
                else
                {
                    Image image = null;
                    if (credito.FOTO!=null) {
                        image = Image.GetInstance(credito.FOTO);
                        image.ScaleToFit(50, 200);
                    }

                    float[] column_widths = { 3, 1 };
                    PdfPTable table_imagen = new PdfPTable(column_widths);
                    table_imagen.WidthPercentage = 100f;
                    table_imagen.DefaultCell.UseAscender = true;
                    table_imagen.DefaultCell.UseDescender = true;

                    cell = new PdfPCell(new Phrase("FIRMA ELECTRÓNICA", font_texto_firma_negrita));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, null, solid, null);
                    table_imagen.AddCell(cell);

                    if (image != null)
                    {
                        cell = new PdfPCell(image);
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(null, solid, solid, solid);
                        cell.Rowspan = 5;
                        cell.Padding = 2;
                        table_imagen.AddCell(cell);
                    }
                    else
                    {
                        cell = new PdfPCell();
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.CellEvent = new CustomBorder(null, solid, solid, solid);
                        cell.Rowspan = 5;
                        cell.Padding = 2;
                        table_imagen.AddCell(cell);
                    }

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

                    float[] columnWidths_firma ={ 1, 1 };
                    table = new PdfPTable(columnWidths_firma);
                    table.WidthPercentage = 100;
                    table.DefaultCell.UseAscender = true;
                    table.DefaultCell.UseDescender = true;

                    cell = new PdfPCell();
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    table.AddCell(cell);

                    cell = new PdfPCell(table_imagen);
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    table.AddCell(cell);

                    cell = new PdfPCell();
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    table.AddCell(cell);

                    cell = new PdfPCell(new Phrase("FIRMA DEL QUE AUTORIZA", font_texto_firma));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    table.AddCell(cell);

                    document.Add(table);
                }

                table_general = new PdfPTable(columnWidthGeneral);
                table_general.WidthPercentage = 100;
                table_general.DefaultCell.UseAscender = true;
                table_general.DefaultCell.UseDescender = true;

                cell = new PdfPCell(new Phrase("No llenar por el docente", font_texto_bold_italic));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.Colspan = 2;
                table_general.AddCell(cell);

                float[] columnWidthsD = { 2, 0.2f, 4 };
                table = new PdfPTable(columnWidthsD);
                table.WidthPercentage=100;
                table.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;
                table.SpacingAfter=20;

                cell = new PdfPCell(new Phrase("Datos del Garante (Fiador Solidario)", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent=new CustomBorder(solid, solid, solid, null);
                cell.FixedHeight=50;
                cell.Colspan=3;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("Apellidos y Nombres", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell.CellEvent=new CustomBorder(solid, null, null, null);
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell.CellEvent=new CustomBorder(null, null, null, null);
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell.CellEvent=new CustomBorder(null, solid, null, null);
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("D.N.I.", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell.CellEvent=new CustomBorder(solid, null, null, null);
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell.CellEvent=new CustomBorder(null, null, null, null);
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell.CellEvent=new CustomBorder(null, solid, null, null);
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("Firma y Huella Dactilar : ..........................................", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.FixedHeight=50;
                cell.Colspan=3;
                cell.CellEvent=new CustomBorder(solid, solid, null, solid);
                table.AddCell(cell);

                cell = new PdfPCell(table);
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(dashline, dashline, dashline, dashline);
                cell.Colspan = 2;
                cell.Padding = 10;
                table_general.AddCell(cell);

                document.Add(table_general);

                document.Close();


            }
            catch (Exception ex)
            {
                if (document != null)
                    document.Close();
            }
            return arrayOutputStream_o;
        }
    }
}