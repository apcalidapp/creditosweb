using iTextSharp.text;
using iTextSharp.text.pdf;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{ 
    public class DocumentoPagareCafae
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
                Font font_texto = FontFactory.GetFont("Helvetica", 8, Font.NORMAL);
                Font font_texto_bold = FontFactory.GetFont("Helvetica", 9F, Font.BOLD);
                Font font_texto_bold_blanco = FontFactory.GetFont("Helvetica", 10F, Font.BOLD);
                font_texto_bold_blanco.Color = BaseColor.WHITE;
                Font font_texto_bold_italic = FontFactory.GetFont("Helvetica-Bold", 10F, Font.ITALIC);

                Font font_texto_firma = FontFactory.GetFont("Helvetica", 7F, Font.NORMAL);
                Font font_texto_firma_negrita = FontFactory.GetFont("Helvetica", 7F, Font.BOLD);
                string texto = "";

                //Firma
                PdfPTable table = null;
                Paragraph parrafo = null;
                PdfPCell cell = null;
                
                if (!facial)
                {
                    float[] columnWidths_firma = { 1 };
                    table = new PdfPTable(columnWidths_firma);
                    table.WidthPercentage = 100;
                    table.DefaultCell.UseAscender = true;
                    table.DefaultCell.UseDescender = true;

                    parrafo = new Paragraph("FIRMA(S) DE (DE LOS) CLIENTE(S)", font_texto);
                    parrafo.Alignment = Element.ALIGN_CENTER;

                    cell = new PdfPCell(new Phrase(" ", font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.FixedHeight = 90;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    table.AddCell(cell);

                    cell = new PdfPCell(parrafo);
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.CellEvent = new CustomBorder(null, null, solid, null);
                    table.AddCell(cell);
                    
                }
                else
                {
                    Image image = null;
                    if (credito.FOTO != null)
                    {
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

                    float[] columnWidths_firma = { 0.5f, 4.5f, 0.5f };
                    table = new PdfPTable(columnWidths_firma);
                    table.WidthPercentage = 100;
                    table.DefaultCell.UseAscender = true;
                    table.DefaultCell.UseDescender = true;
                    table.SpacingBefore = 25;

                    cell = new PdfPCell();
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    cell.FixedHeight = 60;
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

                    cell = new PdfPCell();
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    table.AddCell(cell);

                    cell = new PdfPCell(new Phrase("FIRMA DEL QUE AUTORIZA", font_texto_firma));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    table.AddCell(cell);

                    cell = new PdfPCell();
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    table.AddCell(cell);
                }


                //1
                parrafo = new Paragraph("No llenar por el docente", font_texto_bold_italic);
                parrafo.Alignment = Element.ALIGN_LEFT;
                parrafo.SpacingAfter = 2;
                document.Add(parrafo);


                float[] columnWidthGeneral = { 1,1 };
                PdfPTable table_general = new PdfPTable(columnWidthGeneral);
                table_general.WidthPercentage = 100;
                table_general.DefaultCell.UseAscender = true;
                table_general.DefaultCell.UseDescender = true;
                table_general.SpacingAfter = 5;
 

                cell = new PdfPCell(new Phrase("VENCIMIENTO: ..................................", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell.CellEvent = new CustomBorder(dashline, dashline, dashline, null);
                cell.Colspan = 2;
                cell.PaddingLeft = 5;
                cell.PaddingRight = 5;
                cell.FixedHeight = 20;
                table_general.AddCell(cell);

                cell = new PdfPCell(new Phrase("REF.: CONTRATO DE CRÉDITO N°:", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.CellEvent = new CustomBorder(dashline, dashline, null, null);
                cell.PaddingLeft = 5;
                cell.Colspan = 2;
                table_general.AddCell(cell);

                cell = new PdfPCell(new Phrase("NOMBRE DEL DEUDOR:", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.CellEvent = new CustomBorder(dashline, dashline, null, null);
                cell.PaddingLeft = 5;
                cell.Colspan = 2;
                table_general.AddCell(cell);

                cell = new PdfPCell(new Phrase("CUENTA ASOCIADA:", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.CellEvent = new CustomBorder(dashline, dashline, null, null);
                cell.PaddingLeft = 5;
                cell.Colspan = 2;
                table_general.AddCell(cell);

                cell = new PdfPCell(new Phrase("IMPORTE: ...........................................  (.....................................................................................................................................................)", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.CellEvent = new CustomBorder(dashline, dashline, null, null);
                cell.PaddingLeft = 5;
                cell.PaddingRight = 5;
                cell.Colspan = 2;
                table_general.AddCell(cell);

                cell = new PdfPCell(new Phrase("MONEDA: ............................................", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.CellEvent = new CustomBorder(dashline, dashline, null, null);
                cell.PaddingLeft = 5;
                cell.Colspan = 2;
                table_general.AddCell(cell);

                cell = new PdfPCell(new Phrase(" "));
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(dashline, dashline, null, null);
                cell.Colspan = 2;
                cell.FixedHeight = 5;
                table_general.AddCell(cell);


                cell = new PdfPCell(new Phrase("PAGARE", font_texto_bold_blanco));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.CellEvent = new CustomBorder(dashline, dashline, null, null);
                cell.BackgroundColor = BaseColor.BLACK;               
                cell.Colspan = 2;
                cell.FixedHeight = 20;
                table_general.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;                
                cell.CellEvent = new CustomBorder(dashline, dashline, null, null);
                cell.Colspan = 2;
                table_general.AddCell(cell);

                //texto partido
                texto = "(Emitido de conformidad con el artículo 10° de la Ley N° 27287 y la Circular SBS N° G-0090-2001).\n"
                    + "Pagaré(mos) solidariamente a la orden del DERRAMA MAGISTERIAL (RUC N° 20136424867), en la fecha de vencimiento indicada, la suma de______________, importe que corresponde a la liquidación de las sumas que adeudo(damos) a DERRAMA MAGISTERIAL en virtud del contrato de crédito de la referencia.\n"
                    + "Desde su fecha de vencimiento y hasta su total cancelación el importe de este pagaré devengará intereses compensatorios y moratorios. La constitución en mora será automática. Asimismo, hasta la fecha de su total cancelación abonaré(mos) además las comisiones y gastos que se originen.\n"
                    + "Las tasas de intereses compensatorios, moratorios, así como las comisiones y gastos que me(nos) obligo(amos) a pagar según el párrafo precedente, figuran en el tarifario de DERRAMA MAGISTERIAL que declaro(amos) conocer y aceptar. el mismo que se encuentra a mi(nuestra) disposición en sus oficinas y puede ser modificado unilateralmente por DERRAMA MAGISTERIAL, siendo suficiente mecanismo de comunicación la publicación del tarifario en las oficinas de DERRAMA MAGISTERIAL. Las tasas aplicables a los intereses compensatorios, moratorios, así como las comisiones y gastos señalados serán las más altas que";
                
                cell = new PdfPCell(new Phrase(texto, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.CellEvent = new CustomBorder(dashline, null, null, null);
                cell.PaddingLeft = 5;
                cell.PaddingRight = 5;

                table_general.AddCell(cell);


                texto = "DERRAMA MAGISTERIAL tenga al momento del pago o, a la elección de DERRAMA MAGISTERIAL, cualquiera de las tasas de interés, comisiones y gastos que hubiera tenido vigentes desde el momento de la emisión del presente título.\n"
                    + "Este pagaré no requerirá protesto para su ejecución. Sin embargo, el tenedor podrá protestarlo, en cuyo caso asumiré(mos) los gastos y comisiones de dicha diligencia.\n"
                    + "Acepto(amos) las prórrogas totales o parciales que se anoten en este documento aun cuando estén suscritas por mi (nosotros). Este pagaré podrá ser libremente transferido y negociado por el tenedor.\n"
                    + "Este pagaré, así como sus prórrogas, no constituirán novación de la obligación contenida en el contrato de la referencia; y de conformidad con el artículo 1233 del Código Civil, su emisión, prórroga o renovación no extinguirá en ningún caso la obligación principal o primitiva, aun cuando se perjudique por cualquier causa.\n"
                    + "Este pagaré tiene naturaleza mercantil y se sujeta a las disposiciones de la Ley de Títulos Valores, la Ley de Bancos y al proceso ejecutivo señalado en el Código Procesal Civil en su caso.\n"
                    + "Para elector de la ejecución de este título valor señalo (amos) como mi (nuestro) domicilio el consignado en la parte interior del mismo y me (nos) someto(emos) a la jurisdicción de los jueces ___________________";
                
                cell = new PdfPCell(new Phrase(texto, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.CellEvent = new CustomBorder(null, dashline, null, null);
                cell.PaddingLeft = 5;
                cell.PaddingRight = 5;
                table_general.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(dashline, dashline, null, null);
                cell.Colspan = 2;
                table_general.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(dashline, dashline, null, null);
                cell.Colspan = 2;
                table_general.AddCell(cell);



                float[] columnWidth0 = { 1 };
                PdfPTable table0 = new PdfPTable(columnWidth0);
                table0.WidthPercentage = 100;
                table0.DefaultCell.UseAscender = true;
                table0.DefaultCell.UseDescender = true;

                cell = new PdfPCell(new Phrase("                                                            de                               del         ", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell.CellEvent = new CustomBorder(null, null, null, solid);
                cell.FixedHeight = 30;
                cell.PaddingLeft = 5;
                table0.AddCell(cell);

                cell = new PdfPCell(new Phrase("           Localidad", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingLeft = 5;
                table0.AddCell(cell);

                float[] columnWidth1 = { 4.5f, 1 };
                PdfPTable table1 = new PdfPTable(columnWidth1);
                table1.WidthPercentage = 100;
                table1.DefaultCell.UseAscender = true;
                table1.DefaultCell.UseDescender = true;

                cell = new PdfPCell(new Phrase("Nombre(s)/Razón Social", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                table1.AddCell(cell);

                cell = new PdfPCell(new Phrase("D.N.I/R.U.C", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                table1.AddCell(cell);

                cell = new PdfPCell(new Phrase(credito.ASOAPENOM, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                table1.AddCell(cell);

                cell = new PdfPCell(new Phrase(credito.ASODNI, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                table1.AddCell(cell);

                cell = new PdfPCell(table1);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.CellEvent = new CustomBorder(null, null, null, solid);
                cell.PaddingLeft = 5;
                table0.AddCell(cell);

                cell = new PdfPCell(new Phrase("Domicilio:", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingLeft = 5;
                table0.AddCell(cell);

                cell = new PdfPCell(new Phrase(credito.ASODIR, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.CellEvent = new CustomBorder(null, null, null, solid);
                cell.PaddingLeft = 5;
                table0.AddCell(cell);

                cell = new PdfPCell(new Phrase("Representante(s):", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingLeft = 5;
                table0.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.CellEvent = new CustomBorder(null, null, null, solid);
                cell.PaddingLeft = 5;
                table0.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(dashline, dashline, null, null);
                cell.Colspan = 2;
                cell.FixedHeight = 20;
                table_general.AddCell(cell);

                cell = new PdfPCell(table0);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.CellEvent = new CustomBorder(dashline, null, null, null);
                cell.PaddingLeft = 5;
                table_general.AddCell(cell);

                cell = new PdfPCell(table);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.CellEvent = new CustomBorder(null, dashline, null, null);
                cell.PaddingLeft = 5;
                table_general.AddCell(cell);


                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(dashline, dashline, null, null);
                cell.Colspan = 2;
                cell.FixedHeight = 20;
                table_general.AddCell(cell);
               

                cell = new PdfPCell(new Phrase("FIANZA", font_texto_bold_blanco));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.CellEvent = new CustomBorder(dashline, dashline, null, null);
                cell.BackgroundColor = BaseColor.BLACK;
                cell.Colspan = 2;
                cell.FixedHeight = 20;
                table_general.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(dashline, dashline, null, null);
                cell.Colspan = 2;
                table_general.AddCell(cell);

                //texto partido
                texto = "Me(nos) constituyo(constituimos) en fiador(es) solidario(s) de __________________________________________________por las obligaciones contraídas en este pagaré, comprometiéndome(nos) a responder por el importe señalado en este título valor, los intereses compensatorios, moratorios, comisiones y gastos que se originen; así como por cualquier otra obligación derivada de este pagaré.\n"
                    + "Si mi(nuestro) fiado(a) no cancelara o amortizara este pagaré en los plazos fijados en este título, me comprometo(comprometemos) a pagar el importe adeudado por mi fiado(a), incluyendo el importe del pagaré y los intereses compensatorios, moratorios, comisiones y gastos que se generen; así como cualquier otra obligación derivada de este pagaré.\n"
                    + "Acepto(aceptamos) las prórrogas totales o parciales que se anoten en este documento. aun cuando no estén suscritas por mi (nosotros).";

                cell = new PdfPCell(new Phrase(texto, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.CellEvent = new CustomBorder(dashline, null, null, null);
                cell.PaddingLeft = 5;
                cell.PaddingRight = 5;

                table_general.AddCell(cell);


                texto = "Esta fianza es por plazo indefinido y estará en vigor mientras se encuentre en vigencia la obligación garantizada. Consecuentemente, renuncio (renunciamos) al derecho previsto por el articulo1899° del Código Civil.\n"
                    + "En caso yo(nosotros) cumpIa (cumpliéramos) con abonar todo o parte de la suma adeudada por mí(nuestro) fiado(a) en razón de este pagaré, renuncio (renunciamos) desde ya a solicitar a Derrama Magisterial la transferencia de las garantías constituidas a su favor por el emitente de este pagaré.\n"
                    + "Renuncio(renunciamos) al fuero de mi(nuestro) domicilio sometiéndome(nos) a los jueces y tribunales del distrito judicial de _____________________\n"
                    + "Cualquier cambio de domicilio deI (los) fiador(res) señalados en este documento, para ser válido deberá ser comunicado a Derrama Magisterial mediante Carta Notarial.";                    

                cell = new PdfPCell(new Phrase(texto, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.CellEvent = new CustomBorder(null, dashline, null, null);
                cell.PaddingLeft = 5;
                cell.PaddingRight = 5;
                table_general.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(dashline, dashline, null, null);
                cell.Colspan = 2;
                table_general.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(dashline, dashline, null, null);
                cell.Colspan = 2;
                table_general.AddCell(cell);

                table0 = null;
                table0 = new PdfPTable(columnWidth0);
                table0.WidthPercentage = 100;
                table0.DefaultCell.UseAscender = true;
                table0.DefaultCell.UseDescender = true;

                cell = new PdfPCell(new Phrase("                                                            de                               del         ", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell.CellEvent = new CustomBorder(null, null, null, solid);
                cell.FixedHeight = 30;
                cell.PaddingLeft = 5;
                table0.AddCell(cell);

                cell = new PdfPCell(new Phrase("           Localidad", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingLeft = 5;
                table0.AddCell(cell);


                table1 = null;
                table1 = new PdfPTable(columnWidth1);
                table1.WidthPercentage = 100;
                table1.DefaultCell.UseAscender = true;
                table1.DefaultCell.UseDescender = true;

                cell = new PdfPCell(new Phrase("Nombre(s)/Razón Social", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                table1.AddCell(cell);

                cell = new PdfPCell(new Phrase("D.N.I/R.U.C", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                table1.AddCell(cell);

                cell = new PdfPCell(new Phrase(credito.ASOAPENOM, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                table1.AddCell(cell);

                cell = new PdfPCell(new Phrase(credito.ASODNI, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                table1.AddCell(cell);

                cell = new PdfPCell(table1);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.CellEvent = new CustomBorder(null, null, null, solid);
                cell.PaddingLeft = 5;
                table0.AddCell(cell);

                cell = new PdfPCell(new Phrase("Domicilio:", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingLeft = 5;
                table0.AddCell(cell);

                cell = new PdfPCell(new Phrase(credito.ASODIR, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.CellEvent = new CustomBorder(null, null, null, solid);
                cell.PaddingLeft = 5;
                table0.AddCell(cell);

                cell = new PdfPCell(new Phrase("Representante(s):", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingLeft = 5;
                table0.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.CellEvent = new CustomBorder(null, null, null, solid);
                cell.PaddingLeft = 5;
                table0.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(dashline, dashline, null, null);
                cell.Colspan = 2;
                cell.FixedHeight = 20;
                table_general.AddCell(cell);

                cell = new PdfPCell(table0);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.CellEvent = new CustomBorder(dashline, null, null, null);
                cell.PaddingLeft = 5;
                table_general.AddCell(cell);

                cell = new PdfPCell(table);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.CellEvent = new CustomBorder(null, dashline, null, null);
                cell.PaddingLeft = 5;
                table_general.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(dashline, dashline, null, dashline);
                cell.Colspan = 2;
                cell.FixedHeight = 10;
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