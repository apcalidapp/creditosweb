using iTextSharp.text;
using iTextSharp.text.pdf;
using iTextSharp.xmp.impl;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class DocumentoConvenioCompraDeudaCafae
    {
        public MemoryStream crear(CreditoEntity credito, bool facial = false) {
            MemoryStream arrayOutputStream_o = new MemoryStream();
            Document document = new Document(PageSize.A4);
            try
            {
                LineDash solid = new SolidLine();
                solid.setLineaWidth(0.5f);


                document.SetMargins(20, 20, 15, 15);
                PdfWriter writer = PdfWriter.GetInstance(document, arrayOutputStream_o);
                HeaderPAPageEvent pageEvent = new HeaderPAPageEvent();
                writer.PageEvent = pageEvent;
                document.Open();

                Font font_titulo = FontFactory.GetFont("Helvetica", 14F, Font.BOLD);
                Font font_subtitulo = FontFactory.GetFont("Helvetica", 9F, Font.BOLD);
                Font font_texto = FontFactory.GetFont("Helvetica", 8F, Font.NORMAL);
                Font font_texto_cursiva = FontFactory.GetFont("Helvetica", 8F, Font.ITALIC);
                Font font_texto_firma = FontFactory.GetFont("Helvetica", 7F, Font.NORMAL);
                Font font_texto_firma_negrita = FontFactory.GetFont("Helvetica", 7F, Font.BOLD);

                Font font_texto_bold = FontFactory.GetFont("Helvetica", 8.5F, Font.BOLD);
                Font font_texto_9 = FontFactory.GetFont("Helvetica", 9F, Font.NORMAL);

                Font font_texto_pie_pagina_indice = FontFactory.GetFont("Helvetica", 5F, Font.NORMAL);
                Font font_texto_pie_pagina = FontFactory.GetFont("Helvetica", 8F, Font.NORMAL);
                Font font_texto_pie_pagina_bold = FontFactory.GetFont("Helvetica", 8F, Font.BOLD);

                Font font_Datos = FontFactory.GetFont("Helvetica", 9F, Font.NORMAL);
                Font font_Datos_bold = FontFactory.GetFont("Helvetica", 9F, Font.BOLD);
                Font font_Datos_Dir = FontFactory.GetFont("Helvetica", 7F, Font.NORMAL);

                
                Paragraph parrafo = new Paragraph();

                Chunk chunkTitulo = new Chunk("CONVENIO DE COMPRA DE DEUDA", font_titulo);
                chunkTitulo.SetUnderline(2,-3);
                parrafo.Add(chunkTitulo);
                parrafo.Alignment = Element.ALIGN_CENTER;
                parrafo.SpacingAfter = 10;
                parrafo.SpacingBefore = 2;
                document.Add(parrafo);

                //Columna 1
                float[] columnWidths = { 1 };
                PdfPTable table1 = new PdfPTable(columnWidths);
                table1.WidthPercentage = 100f;
                table1.DefaultCell.UseAscender = true;
                table1.DefaultCell.UseDescender = true;
                table1.DefaultCell.Padding = 4;


                Chunk chunkSubTitulo = new Chunk("TÉRMINOS Y CONDICIONES\n", font_subtitulo);
                chunkSubTitulo.SetUnderline(2, -3);
                parrafo = new Paragraph(chunkSubTitulo);
                parrafo.SpacingAfter = 10;
                parrafo.SpacingBefore = 2;
                document.Add(parrafo);

                parrafo = new Paragraph(new Chunk("Mediante el presente documento El ", font_texto));
                parrafo.SetLeading(1.0f, 3.0f);
                parrafo.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo.Add(new Chunk("DOCENTE ", font_texto_bold));
                parrafo.Add(new Chunk("acepta los términos y condiciones respecto a la operación de compra de deuda que le ofrece DERRAMA "+
                                        "según las clausulas y condiciones siguientes:\n", font_texto));


                parrafo.Add(new Chunk("1. OPERATIVA. ", font_texto_bold));
                parrafo.Add(new Chunk("Por el presente documento el DOCENTE instruye a DERRAMA para que emita órdenes de pago en su nombre "+
                                        "y representación, respecto a las obligaciones (en adelante las Obligaciones) detalladas en la ", font_texto));
                parrafo.Add(new Chunk("\"Autorización de Pago de Deudas y Desembolso\" ", font_texto_cursiva));
                parrafo.Add(new Chunk("que figura en el reverso del presente documento (en adelante, la Autorización), hasta por el importe "+
                                    "que DERRAMA haya aprobado. DERRAMA se limitará a emitir las órdenes de pago por los importes de las "+
                                    "Obligaciones, no correspondiéndole realizar la cancelación de la deuda, el cierre de alguna cuenta, "+
                                    "o la reducción o recálculo de los intereses aplicables a las Obligaciones, siendo dichas gestiones de "+
                                    "entera responsabilidad del DOCENTE.\n", font_texto));

                parrafo.Add(new Chunk("2. RESPONSABILIDAD. ", font_texto_bold));
                parrafo.Add(new Chunk("DERRAMA no asumirá responsabilidad alguna: (i) si no es posible pagar las Obligaciones o, en general, si se"+
                                    "presentara cualquier inconveniente o inexactitud en el pago, derivado de deficiencias o errores en la "+
                                    "información proporcionada por el DOCENTE o los acreedores de éste; (ii) por cualquier acto u omisión del "+
                                    "DOCENTE o del acreedor del DOCENTE que ocasionen el pago parcial tardío o defectuoso de las Obligaciones; "+
                                    "y (iv) por las posibles afiliaciones que el DOCENTE pueda haber realizado con dichas cuenta.\n", font_texto));

                parrafo.Add(new Chunk("3. ÓRDENES DE PAGO/ DESEMBOLSO. ", font_texto_bold));
                parrafo.Add(new Chunk("DERRAMA emitirá órdenes de pago a nombre de las entidades registradas en la Autorización por el importe indicado "+
                                    "en ella por el DOCENTE. El pago se realizará por: i)intermediación de PROSEGUR según las entidades cuya deuda "+
                                    "se adquiera, y mediante cita, para lo cual PROSEGUR agendará fecha y hora con el DOCENTE para realizar el "+
                                    "proceso de cancelación de las Obligaciones, ii) emisión de cheques de gerencia no negociable a nombre de las " +
                                    "entidades registradas en la Autorización por el importe indicado por el DOCENTE a fin de que el DOCENTE efectúe "+
                                    "directamente el pago de las Obligaciones. Para las operaciones bajo la modalidad denominada ", font_texto));
                parrafo.Add(new Chunk("Compra de Deuda Plus", font_texto_cursiva ));
                parrafo.Add(new Chunk("1", font_texto_pie_pagina_indice).SetTextRise(5f));
                parrafo.Add(new Chunk(", el diferencial en efectivo será desembolsado a el DOCENTE mediante: i) entrega en efectivo; ii) "+
                                    "Orden de Pago BCP; iii) Transferencia Interbancaria BCP-BN; o iv) Transferencia BCP. La entrega del diferencial en "+
                                    "efectivo se realizará previa confirmación a DERRAMA de la " +
                                    "cancelación de las Obligaciones, y será desembolsado dentro del plazo de " +
                                    "las 24 horas después de recibida dicha confirmación.", font_texto));                
                parrafo.Add(new Chunk("\nPara las cancelaciones de crédito en la entidad CAFAE, la DERRAMA realizará el desembolso del dinero vía transferencia interbancaria a "
                        +"la cuenta señalada previamente por CAFAE, siendo responsabilidad de CAFAE la ejecución del proceso de cancelación de los saldos de deuda a las entidades "
                        +"bancarias correspondientes. En ese sentido, DERRAMA queda exonerada de responsabilidad ante cualquier incidencia que pueda generarse "
                        +"en la ejecución de dicho proceso. ", font_texto));
                parrafo.Add(new Chunk("\n4. OBLIGACIONES. ", font_texto_bold));
                parrafo.Add(new Chunk("Es responsabilidad del DOCENTE: i) En relación con la intermediación de PROSEGUR, asistir a la fecha agendada y entregar los documentos " +
                    "sustentatorios", font_texto));
                parrafo.Add(new Chunk(
                "de la cancelación de las obligaciones al personal de PROSEGUR, ii) En relación con la " +
                    "emisión de cheques de gerencia no negociables, recoger el título valor en la agencia BCP registrada, " +
                    " realizar el pago de todas las obligaciones detalladas en la ", font_texto));
                parrafo.Add(new Chunk("\"Autorización de Pago de Deudas y Desembolso\" ", font_texto_cursiva));
                parrafo.Add(new Chunk(" y remitir a Derrama los documentos sustentatorios de la cancelación dentro del plazo establecido en el numeral 5; "+
                    "ante la imposibilidad de realizar la cancelación de las obligaciones deberá devolver el cheque de genencia no negociable en la agencia BCP previa coordinación con Derrama, en caso de pérdida o robo", font_texto));


                //Footer
                float[] columnWidthsFooter = { 1, 1 };
                PdfPTable tableFooter = new PdfPTable(columnWidthsFooter);
                tableFooter.WidthPercentage = 100f;
                tableFooter.DefaultCell.UseAscender = true;
                tableFooter.DefaultCell.UseDescender = true;
                tableFooter.DefaultCell.Padding = 4;

                PdfPCell cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.SetLeading(12, 0);
                cell.Colspan = 2;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tableFooter.AddCell(cell);

                cell = new PdfPCell(new Phrase(" "));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.Colspan = 2;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tableFooter.AddCell(cell);                              

                cell = new PdfPCell(new Phrase(" "));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(null, null, solid, null);
                cell.FixedHeight = 5;
                tableFooter.AddCell(cell);

                cell = new PdfPCell(new Phrase(" "));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.FixedHeight = 5;
                tableFooter.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.SetLeading(1.5f, 0.5f);
                Chunk c1 = new Chunk("1", font_texto_pie_pagina_indice);
                c1.SetTextRise(5f);
                parrafo.Add(c1);
                parrafo.Add(new Chunk(" Compra de deuda Plus: ", font_texto_pie_pagina_bold));
                parrafo.Add(new Chunk(" Modalidad de compra de deuda con el desembolso ", font_texto_pie_pagina));
                parrafo.Add(new Chunk("de un monto adicional sobre el total de la compra.", font_texto_pie_pagina));

                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.Colspan = 2;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.SetLeading(12, 0);
                tableFooter.AddCell(cell);


                cell = new PdfPCell(tableFooter);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.SetLeading(12, 0);


                table1.AddCell(cell);

                /***************************************************************/

                //Firma
                PdfPTable table = null;
                parrafo = null;
                cell = null;                

                if (!facial)
                {
                    float[] columnWidths_firma = {0.5f, 1, 0.5f };
                    table = new PdfPTable(columnWidths_firma);
                    table.WidthPercentage = 100;
                    table.DefaultCell.UseAscender = true;
                    table.DefaultCell.UseDescender = true;

                    parrafo = new Paragraph("FIRMA DE DOCENTE TITULAR", font_texto);
                    parrafo.Alignment = Element.ALIGN_CENTER;

                    cell = new PdfPCell(new Phrase(" ", font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    table.AddCell(cell);

                    cell = new PdfPCell(new Phrase(" ", font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.FixedHeight = 110;
                    cell.CellEvent = new CustomBorder(null, null, null, solid);                   
                    table.AddCell(cell);

                    cell = new PdfPCell(new Phrase(" ", font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    table.AddCell(cell);

                    //
                    cell = new PdfPCell(new Phrase(" ", font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    table.AddCell(cell);

                    cell = new PdfPCell(parrafo);
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    table.AddCell(cell);

                    cell = new PdfPCell(new Phrase(" ", font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    table.AddCell(cell);

                    //
                    cell = new PdfPCell(new Phrase(" ", font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    table.AddCell(cell);

                    cell = new PdfPCell(new Phrase("DNI: "+ credito.ASODNI, font_texto));
                    cell.Border = PdfPCell.NO_BORDER;                    
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.Colspan = 2;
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
                    table_imagen.SpacingBefore = 55;   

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


                PdfPTable table2 = new PdfPTable(columnWidths);
                table2.WidthPercentage = 100f;
                table2.DefaultCell.UseAscender = true;
                table2.DefaultCell.UseDescender = true;

                parrafo = new Paragraph();
                parrafo.SetLeading(1.0f, 3.0f);
                parrafo.Alignment = Element.ALIGN_JUSTIFIED;                
                
                parrafo.Add(new Chunk("del cheque de gerencia no negociable" +
                    "realizar la denuncia policial y remitir la copia certificada.\n" +
                    
                    "En caso de imprevistos " +
                    "que impidan cumplir con lo indicado, estos deberán ser comunicados oportunamente a DERRAMA y dentro " +
                    "de los plazos establecidos para la vigencia de las órdenes de pago.\n", font_texto));

                parrafo.Add(new Chunk("Las partes acuerdan expresamente que, ante la imposibilidad de la cancelación de uno o más saldos de deuda de las entidades en compra "+
                    "de deuda, y habiéndose cancelado de forma efectiva al menos una de dichas deudas, DERRAMA está facultada para ajustar tanto el monto otorgado en el crédito "+
                    "como el monto correspondiente al efectivo plus, a través de una reducción de ambos conceptos, con la correspondiente reducción de la cuota. Queda establecido "+
                    "que cualquier modificación a la que se hace referencia anteriormente será puesta en conocimiento de EL DOCENTE mediante correo electrónico. De no estar conforme "+
                    "con las modificaciones establecidas por DERRAMA, EL DOCENTE podrá solicitar la resolución del Contrato comunicando su decisión por escrito a DERRAMA "+
                    "en un plazo máximo de treinta (30) días calendario. En tal caso, EL DOCENTE deberá cancelar previamente el saldo pendiente de su Crédito. Pasado dicho periodo, "+
                    "DERRAMA da por aceptadas las nuevas condiciones del crédito.\n", font_texto));

                parrafo.Add(new Chunk("5. VIGENCIA DE LAS ÓRDENES DE PAGO. ", font_texto_bold));
                parrafo.Add(new Chunk("Las órdenes de pago tendrán un plazo de vigencia de cinco (5) días hábiles, durante "+
                    "el cual el DOCENTE deberá culminar el proceso de cancelación de las obligaciones. "+
                    "Para el caso de la emisión de cheques de gerencia no negociables, el proceso de cancelación "+
                    "de obligaciones culmina con el envío a Derrama de los documentos sustentatorios de la cancelación de los créditos. "+
                    "Vencido dicho plazo, "+
                    "DERRAMA procederá a anular la(s) orden(es) de pago(s) y la operación bajo la modalidad ", font_texto));
                parrafo.Add(new Chunk("Compra de Deuda Plus", font_texto_cursiva));
                parrafo.Add(new Chunk(", de ser el caso.\n", font_texto));

                parrafo.Add(new Chunk("6. CONTRATO DE CRÉDITO. ", font_texto_bold));
                parrafo.Add(new Chunk("El DOCENTE deberá suscribir una solicitud de crédito, así como también un ", font_texto));
                parrafo.Add(new Chunk("Contrato de Crédito ", font_texto_cursiva));
                parrafo.Add(new Chunk("y sus documentos anexos (", font_texto));
                parrafo.Add(new Chunk("Hoja Resumen y Autorización de Descuento por Planilla Única de Pagos", font_texto_cursiva));
                parrafo.Add(new Chunk(") con DERRAMA, por el importe de las Obligaciones y por el plazo que ambas partes acuerden, "+
                    "previamente a la emisión de las órdenes de pago/desembolso, sometiéndose a los términos y condiciones que se "+
                    "establecen en dicho contrato. En caso de no concretarse la operación de cancelación de las Obligaciones dentro "+
                    "del plazo previsto por causa no atribuible a DERRAMA, el contrato quedará resuelto sin responsabilidad para DERRAMA.\n", font_texto));

                parrafo.Add(new Chunk("7. DECLARACIONES. ", font_texto_bold));
                parrafo.Add(new Chunk("El Cliente declara expresamente que: i) DERRAMA ha cumplido con proporcionarle, previamente a la suscripción del "+
                    "presente documento, toda la información necesaria sobre las características, términos y condiciones de la operación materia del "+
                    "presente documento, la misma que le ha permitido tomar una decisión adecuadamente informada; ii) la deuda que se genere a favor "+
                    "de DERRAMA como resultado de la operación de cancelación de las Obligaciones, se regirá por las disposiciones contenidas en el "+
                    "presente documento y en el ", font_texto));
                parrafo.Add(new Chunk("Contrato de Crédito", font_texto_cursiva));
                parrafo.Add(new Chunk("; y iii) haber recibido una copia del presente documento al momento de la suscripción del mismo.", font_texto));


                //Footer
                float[] columnWidthsFooter2 = { 1 };
                PdfPTable tableFooter2 = new PdfPTable(columnWidthsFooter2);
                tableFooter2.WidthPercentage = 100f;
                tableFooter2.DefaultCell.UseAscender = true;
                tableFooter2.DefaultCell.UseDescender = true;
                tableFooter2.DefaultCell.Padding = 4;

                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.SetLeading(12, 0);
                tableFooter2.AddCell(cell);


                cell = new PdfPCell(table);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tableFooter2.AddCell(cell);


                cell = new PdfPCell(tableFooter2);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.SetLeading(12, 0);

                table2.AddCell(cell);



                float[] columnWidthsx = { 3, 0.1f, 3 };
                PdfPTable tablex = new PdfPTable(columnWidthsx);
                tablex.WidthPercentage = 100f;
                tablex.DefaultCell.UseAscender = true;
                tablex.DefaultCell.UseDescender = true;

                cell = new PdfPCell(table1);
                cell.Border = PdfPCell.NO_BORDER;
                tablex.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                tablex.AddCell(cell);

                cell = new PdfPCell(table2);
                cell.Border = PdfPCell.NO_BORDER;
                tablex.AddCell(cell);


                document.Add(tablex);
               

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