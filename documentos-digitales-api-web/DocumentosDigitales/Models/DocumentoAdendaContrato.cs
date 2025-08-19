using iTextSharp.text;
using iTextSharp.text.pdf;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class DocumentoAdendaContrato
    {
        public MemoryStream crearAdendaContratoPdf(CreditoEntity credito,bool facial=false)
        {
            MemoryStream arrayOutputStream_o = new MemoryStream();
            Document document = new Document(PageSize.A4);
            try
            {

                LineDash solid = new SolidLine();
                solid.setLineaWidth(0.5f);

                document.SetMargins(20, 20, 10, 10);
                PdfWriter writer = PdfWriter.GetInstance(document, arrayOutputStream_o);
                HeaderPAPageEvent pageEvent = new HeaderPAPageEvent();
                writer.PageEvent = pageEvent;
                document.Open();

                Font font_titulo = FontFactory.GetFont("Helvetica", 12F, Font.BOLD);
                Font font_texto = FontFactory.GetFont("Helvetica", 9F, Font.NORMAL);
                Font font_texto_firma = FontFactory.GetFont("Helvetica", 7F, Font.NORMAL);
                Font font_texto_firma_negrita = FontFactory.GetFont("Helvetica", 7F, Font.BOLD);
                Font font_texto_bold = FontFactory.GetFont("Helvetica", 9F, Font.BOLD);

                float[] columnWidthsT = { 1, 0.1f, 1, 1.5F, 0.1F, 2, 0.6F, 0.1f, 1 };
                PdfPTable table = new PdfPTable(columnWidthsT);
                table.WidthPercentage = 100f;
                table.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;

                PdfPCell cell = new PdfPCell(new Phrase("TITULAR", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(credito.ASOAPENOM, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.Colspan = 7;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("D.N.I.", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(credito.ASODNI, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("N° CONTRATO", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(credito.CREDID, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("FECHA", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(credito.CREFOTORG, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("DIRECCIÓN", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table.AddCell(cell);

                string direccion = "";
                if (credito.ASODIR != null)
                {
                    if (credito.ASODIR.Length > 80)
                        direccion = credito.ASODIR.Substring(0, 80);
                    else
                        direccion = credito.ASODIR;
                }
                cell = new PdfPCell(new Phrase(direccion, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.Colspan = 7;
                table.AddCell(cell);

                document.Add(table);

                string texto = "";

                Chunk underline = new Chunk("ADENDA AL CONTRATO DE CRÉDITO", font_titulo);
                underline.SetUnderline(0.1f, -2f); //0.1 thick, -2 y-location

                Paragraph parrafo = new Paragraph();
                parrafo.Alignment = Element.ALIGN_CENTER;
                parrafo.SpacingBefore = 10;
                parrafo.SpacingAfter = 10;
                parrafo.Add(underline);
                document.Add(parrafo);

                float[] columnWidths = { 1 };
                PdfPTable tablex = new PdfPTable(columnWidths);
                tablex.WidthPercentage = 100f;
                tablex.DefaultCell.UseAscender = true;
                tablex.DefaultCell.UseDescender = true;

                cell = new PdfPCell(new Phrase("FONDO DE PROTECCIÓN DE DESGRAVAMEN.-", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                tablex.AddCell(cell);

                texto = "";
                texto += "Es aquel fondo constituido por DERRAMA sobre la base del ";
                texto += "aporte solidario, incluido en la cuota mensual de crédito. El ";
                texto += "fondo es creado, para cubrir el saldo insoluto de la deuda del ";
                texto += "DOCENTE que le ocurra un siniestro y que cumpla las ";
                texto += "condiciones y requisitos establecidos.";

                cell = new PdfPCell(new Phrase(texto, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tablex.AddCell(cell);

                cell = new PdfPCell(new Phrase("APLICACIÓN DEL FONDO DE PROTECCIÓN DE DESGRAVAMEN.-", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                tablex.AddCell(cell);

                texto = "";
                texto += "La aplicación de las tasas del Fondo de Protección de ";
                texto += "Desgravamen, alcanza al DOCENTE Activo, Cesante y ";
                texto += "Contratado y cubre los tipos de siniestros, como sigue: Docente ";
                texto += "Activo, aplica siniestro por fallecimiento e invalidez total y ";
                texto += "permanente; Docente Cesante y Contratado, aplica solo ";
                texto += "siniestro por fallecimiento.\n";
                texto += "El Fondo de Protección de Desgravamen se aplicará al ";
                texto += "DOCENTE deudor, que al mes anterior de ocurrido el siniestro, ";
                texto += "no tengan cuotas de crédito vencidas no pagadas.\n";
                texto += "En caso de producirse pagos de cuotas o cancelaciones de ";
                texto += "saldos de los créditos, a través de Caja DERRAMA y/o Cuenta Recaudadora BCP, posteriores a la fecha del siniestro, el ";
                texto += "docente deudor no será sujeto de aplicación del Fondo Protección Desgravamen, por lo que el importe recibido no será ";
                texto += "objeto de deducción alguna. Únicamente se permitirá registrar las cancelaciones de aquellas cuotas de créditos que hubieran ";
                texto += "estado en proceso de cobranza y que estuviera pendiente la confirmación del descuento por la planilla de remuneraciones respectiva.";

                cell = new PdfPCell(new Phrase(texto, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tablex.AddCell(cell);

                cell = new PdfPCell(new Phrase("RIESGOS CUBIERTOS POR EL FONDO DE PROTECCIÓN DE DESGRAVAMEN.-", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tablex.AddCell(cell);

                texto = "";
                texto += "El FPD cubre, el saldo insoluto del crédito que el docente ";
                texto += "adeude a DERRAMA al momento del Fallecimiento o Invalidez ";
                texto += "Total y Permanente por Accidente o Enfermedad, efectuándose, ";
                texto += "previo trámite y cumplimiento de los requisitos establecidos, la ";
                texto += "aplicación directamente al FPD. ";

                cell = new PdfPCell(new Phrase(texto, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tablex.AddCell(cell);

                cell = new PdfPCell(new Phrase("TASA DE FONDO PROTECCIÓN DESGRAVAMEN (TFPD).-", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tablex.AddCell(cell);

                texto = "";
                texto += "DERRAMA aplicará las tasas mensuales, de acuerdo a cada tipo ";
                texto += "de siniestro y serán las establecidas en el Tarifario de Créditos. ";

                cell = new PdfPCell(new Phrase(texto, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tablex.AddCell(cell);

                cell = new PdfPCell(new Phrase("CUOTA FIJA DE PROTECCIÓN DESGRAVAMEN (PRIMA).-", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tablex.AddCell(cell);

                texto = "";
                texto += "Es el monto constante, resultante del fondo de protección de ";
                texto += "desgravamen, que forma parte de la cuota total del crédito y ";
                texto += "será cobrado por DERRAMA, mensualmente. (" + credito.TASFONDES + " %)";

                cell = new PdfPCell(new Phrase(texto, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tablex.AddCell(cell);

                cell = new PdfPCell(new Phrase("COMPOSICIÓN TOTAL DE LA CUOTA DE AMORTIZACIÓN.-", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tablex.AddCell(cell);

                texto = "";
                texto += "Como parte de la cancelación o pago de las cuotas de créditos ";
                texto += "(total o parcial), se establece el orden y prioridad, para su ";
                texto += "cancelación o pago correspondiente, siguiente: \n";
                texto += " a. Comisión Flat\n";
                texto += " b. Cuota fija Protección Desgravamen.\n";
                texto += " c. Interés compensatorio.\n";
                texto += " d. Capital.\n";
                texto += "Que se detalla en la Hoja Resumen, que se entrega a la ";
                texto += "suscripción del contrato, al DOCENTE";

                cell = new PdfPCell(new Phrase(texto, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tablex.AddCell(cell);

                PdfPTable tabley = new PdfPTable(columnWidths);
                tabley.WidthPercentage = 100f;
                tabley.DefaultCell.UseAscender = true;
                tabley.DefaultCell.UseDescender = true;

                cell = new PdfPCell(new Phrase("VIGENCIA DEL FONDO DE PROTECCIÓN DE DESGRAVAMEN.-", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tabley.AddCell(cell);

                texto = "";
                texto += "El DOCENTE conoce y acepta que el FPD es automático y ";
                texto += "obligatorio al momento de recibirse un crédito otorgado por ";
                texto += "DERRAMA. Entra en vigencia a partir de la emisión del descuento ";
                texto += "y/o pago de la primera cuota de crédito, en cuya estructura, se ";
                texto += "encuentra establecido el fondo y termina una vez cancelado el ";
                texto += "crédito.";

                cell = new PdfPCell(new Phrase(texto, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tabley.AddCell(cell);

                cell = new PdfPCell(new Phrase("EXCLUSIONES DEL FONDO DE PROTECCIÓN DE DESGRAVAMEN.-", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tabley.AddCell(cell);

                texto = "";
                texto += "DERRAMA no reconocerá y se excluirán de la cobertura del FPD ";
                texto += "cuando se presenten los casos siguientes: \n";
                texto += "Que el saldo de la deuda, presente cuotas diferidas y/o haya sido ";
                texto += "cancelado mediante la utilización del Fondo Solidario de ";
                texto += "Contingencia para Créditos Incobrables. Que se hayan obtenidos ";
                texto += "créditos refinanciados. ";

                cell = new PdfPCell(new Phrase(texto, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tabley.AddCell(cell);

                cell = new PdfPCell(new Phrase("MODIFICACIONES AL CONTRATO DE CRÉDITO", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tabley.AddCell(cell);

                texto = "";
                texto += "CLÁUSULA CUARTA: Se adiciona, \"En caso exista un cambio en ";
                texto += "la normativa vigente, el DOCENTE autoriza a DERRAMA que ";
                texto += "unifique sus deudas en una sola a efectos del cobro del saldo ";
                texto += "adeudado\".\n";
                texto += "CLÁUSULA NOVENA: Se adiciona, \"El DOCENTE que tenga la ";
                texto += "condición de asociado autoriza a DERRAMA para que del ";
                texto += "beneficio que le corresponda en el momento de efectuarse la ";
                texto += "liquidación respectiva, se haga la deducción del total o parcial ";
                texto += "adeudado y sobre el saldo se haga la reprogramación de la ";
                texto += "deuda.\"\n";
                texto += "CLÁUSULA SÉPTIMA: Se adiciona, \"En los pagos anticipados, ya ";
                texto += "sea de la totalidad del crédito o por algunas de la cuotas, se ";
                texto += "considerará, también, el Fondo de Protección de Desgravamen\".\n";
                texto += "CLASULA OCTAVA: DERRAMA y el DOCENTE pactan de mutuo acuerdo, contratos a través de medios electrónicos o magnéticos, para lo cual, también a través de estos mismos medios, el DOCENTE deberá AUTORIZAR la afectación de su planilla de haberes para el pago de las cuotas del crédito. En adición a ello, y ante el eventual y posterior requerimiento de DERRAMA MAGISTERIAL, el DOCENTE se obliga a firmar - y poner huella - la CARTA DE AUTORIZACIÓN DE DESCUENTO en su versión escrita. DERRAMA MAGISTERIAL queda autorizada a suspender el desembolso del crédito y/o ANULAR el CONTRATO si el DOCENTE, ante su requerimiento, se niega a firmar la CARTA DE AUTORIZACIÓN DE DESCUENTO. DERRAMA MAGISTERIAL queda obligada, ante el requerimiento del DOCENTE, a ofrecer copia del contrato en el mismo medio en que esta haya sido pactada. Los procedimientos a los cuales puede acudir el DOCENTE para informarse del saldo, estado de cuenta o detalles del cobro del crédito, serán los mismos que aquellos que DERRAMA.\n";
                texto += "El DOCENTE, manifiesta que DERRAMA ha hecho de su ";
                texto += "conocimiento la presente Adenda, en fe de lo cual y para su fiel ";
                texto += "cumplimiento, ambas partes suscriben en señal de conformidad, a ";
                texto += "los ........... días del mes de ................. de ...........";

                cell = new PdfPCell(new Phrase(texto, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tabley.AddCell(cell);

                float[] columnWidths_mensaje = { 5, 0.1f, 5 };
                table = new PdfPTable(columnWidths_mensaje);
                table.WidthPercentage = 100f;
                table.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;

                cell = new PdfPCell(new Phrase("Por la presente Adenda, se incluye en el Contrato de Crédito, la Aplicación del Fondo de Protección de Desgravamen, en los términos y condiciones siguientes:", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Colspan = 3;
                cell.PaddingBottom = 5;
                table.AddCell(cell);

                cell = new PdfPCell(tablex);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                table.AddCell(cell);

                cell = new PdfPCell(tabley);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table.AddCell(cell);

                document.Add(table);
                if (!facial)
                {
                    float[] columnWidthsF = { 5, 0.3f, 5, 0.3f, 5 };
                    table = new PdfPTable(columnWidthsF);
                    table.WidthPercentage = 100f;
                    table.DefaultCell.UseAscender = true;
                    table.DefaultCell.UseDescender = true;
                    table.SpacingBefore = 50;

                    cell = new PdfPCell(new Phrase("DERRAMA MAGISTERIAL\nDNI:", font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.CellEvent = new CustomBorder(null, null, solid, null);
                    table.AddCell(cell);

                    cell = new PdfPCell();
                    cell.Border = PdfPCell.NO_BORDER;
                    table.AddCell(cell);

                    cell = new PdfPCell(new Phrase("FIRMA DEL GARANTE\nDNI:", font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.CellEvent = new CustomBorder(null, null, solid, null);
                    table.AddCell(cell);

                    cell = new PdfPCell();
                    cell.Border = PdfPCell.NO_BORDER;
                    table.AddCell(cell);

                    cell = new PdfPCell(new Phrase("FIRMA DEL DOCENTE TITULAR\nDNI:" + credito.ASODNI, font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.CellEvent = new CustomBorder(null, null, solid, null);
                    table.AddCell(cell);

                    document.Add(table);
                }
                else
                {
                    Image image = Image.GetInstance(credito.FOTO);
                    image.ScaleToFit(50, 200);

                    float[] column_widths = { 3, 1 };
                    PdfPTable table_imagen = new PdfPTable(column_widths);
                    table_imagen.WidthPercentage = 100f;
                    table_imagen.DefaultCell.UseAscender = true;
                    table_imagen.DefaultCell.UseDescender = true;

                    cell = new PdfPCell(new Phrase("FIRMA ELECTRÓNICA", font_texto_firma_negrita));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, null, solid, null);
                    table_imagen.AddCell(cell);

                    cell = new PdfPCell(image);
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, solid, solid, solid);
                    cell.Rowspan = 5;
                    cell.Padding = 2;
                    table_imagen.AddCell(cell);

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

                    float[] columnWidthsF = { 3, 0.3f, 3, 0.3f, 5 };
                    table = new PdfPTable(columnWidthsF);
                    table.WidthPercentage = 100f;
                    table.DefaultCell.UseAscender = true;
                    table.DefaultCell.UseDescender = true;

                    cell = new PdfPCell();
                    cell.Border = PdfPCell.NO_BORDER;
                    table.AddCell(cell);

                    cell = new PdfPCell();
                    cell.Border = PdfPCell.NO_BORDER;
                    table.AddCell(cell);

                    cell = new PdfPCell();
                    cell.Border = PdfPCell.NO_BORDER;
                    table.AddCell(cell);

                    cell = new PdfPCell();
                    cell.Border = PdfPCell.NO_BORDER;
                    table.AddCell(cell);

                    cell = new PdfPCell(table_imagen);
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_CENTER;
                    table.AddCell(cell);

                    cell = new PdfPCell(new Phrase("DERRAMA MAGISTERIAL\nDNI:", font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.CellEvent = new CustomBorder(null, null, solid, null);
                    table.AddCell(cell);

                    cell = new PdfPCell();
                    cell.Border = PdfPCell.NO_BORDER;
                    table.AddCell(cell);

                    cell = new PdfPCell(new Phrase("FIRMA DEL GARANTE\nDNI:", font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.CellEvent = new CustomBorder(null, null, solid, null);
                    table.AddCell(cell);

                    cell = new PdfPCell();
                    cell.Border = PdfPCell.NO_BORDER;
                    table.AddCell(cell);

                    cell = new PdfPCell(new Phrase("FIRMA DEL QUE AUTORIZA", font_texto_firma));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_CENTER;
                    cell.CellEvent = new CustomBorder(null, null, solid, null);
                    table.AddCell(cell);

                    document.Add(table);
                }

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