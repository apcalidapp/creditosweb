using iTextSharp.text;
using iTextSharp.text.pdf;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class DocumentoFormacionAdendaConvenioV3: DocumentoGenerico
    {
        public MemoryStream crear(CreditoEntity credito, bool facial = false) {
            MemoryStream outputStream = new MemoryStream();
            Document document = new Document(PageSize.A4);
            string tab = "      ";
            try
            {
                document.SetMargins(15, 15, 10, 10);
                PdfWriter writer = PdfWriter.GetInstance(document, outputStream);
                HeaderPAPageEvent pageEvent = new HeaderPAPageEvent();
                writer.PageEvent = pageEvent;
                document.Open();

                /**********************************************************************/
                Paragraph parrafo = null;
                parrafo = new Paragraph("ADENDA DEL CONTRATO DE CRÉDITO\nPARA EL CONVENIO FORMACIÓN", font_titulo);
                parrafo.Alignment = Element.ALIGN_CENTER;
                parrafo.SpacingBefore = 20;
                parrafo.SpacingAfter = 20;
                document.Add(parrafo);

                /********** agregando la primera columna de la página 1 ***********************/
                float[] columnWidths = { 1 };
                PdfPTable table1 = new PdfPTable(columnWidths);
                table1.WidthPercentage = 100f;
                table1.DefaultCell.UseAscender = true;
                table1.DefaultCell.UseDescender = true;
            
                parrafo = new Paragraph("Mediante el presente documento El ", font_texto);
                parrafo.Add(new Chunk("DOCENTE", font_texto_bold));
                parrafo.Add(new Chunk(" acepta los términos y condiciones respecto al ", font_texto));
                parrafo.Add(new Chunk("financiamiento con fines educativos", font_texto_bold));
                parrafo.Add(new Chunk(" que le ofrece la Derrama Magisterial según las cláusulas siguientes:\n\n", font_texto));

                addCellParagraph(parrafo, table1, Element.ALIGN_TOP, Element.ALIGN_JUSTIFIED);

                float[] widths2 = { 0.3f, 2.7f };
                PdfPTable tableContent = new PdfPTable(widths2);
                tableContent.WidthPercentage = 100f;
                tableContent.DefaultCell.UseAscender = true;
                tableContent.DefaultCell.UseDescender = true;

                PdfPTable table2 = new PdfPTable(columnWidths);
                table2.WidthPercentage = 100f;
                table2.DefaultCell.UseAscender = true;
                table2.DefaultCell.UseDescender = true;
                
                /******************* ANTECEDENTES ***************************/


                addCellText("1. ANTECEDENTES.\n\n", font_texto_bold, tableContent,  Element.ALIGN_TOP, Element.ALIGN_LEFT, 2);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("La Derrama Magisterial (en adelante, “", font_texto));
                parrafo.Add(new Chunk("LA DERRAMA", font_texto_bold));
                parrafo.Add(new Chunk("”) y La Universidad Pedagógica Nacional (en adelante, “ ", font_texto));
                parrafo.Add(new Chunk("LA UNIVERSIDAD", font_texto_bold));
                parrafo.Add(new Chunk("”), suscribieron un Convenio Marco de Cooperación Interinstitucional que involucró a ", font_texto));
                parrafo.Add(new Chunk("LA UNIVERSIDAD", font_texto_bold));
                parrafo.Add(new Chunk(", la Internacional de la Educación, el Sindicato Unitario de Trabajadores en la Educación del Perú y ", font_texto));
                parrafo.Add(new Chunk("LA DERRAMA", font_texto_bold));
                parrafo.Add(new Chunk(".\n", font_texto));
                addCellText("1.1", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellParagraph(parrafo, tableContent);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Como consecuencia de dicho Convenio Marco, ", font_texto));
                parrafo.Add(new Chunk("LA DERRAMA ", font_texto_bold));
                parrafo.Add(new Chunk("y ", font_texto));
                parrafo.Add(new Chunk("LA UNIVERSIDAD ", font_texto_bold));
                parrafo.Add(new Chunk("formalizaron un Convenio Específico, destinado a profundizar las acciones de cooperación entre estas instituciones y  ", font_texto));
                parrafo.Add(new Chunk("EL DOCENTE ", font_texto_bold));
                parrafo.Add(new Chunk(", dando lugar al presente Convenio de Formación.\n\n", font_texto));
                addCellText("1.2", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellParagraph(parrafo, tableContent);
                

                /******************* PARTES ***************************/
                addCellText("2. LAS PARTES.\n\n", font_texto_bold, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT, 2);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("EL DOCENTE", font_texto_bold));
                parrafo.Add(new Chunk(" es una persona natural, afiliada a ", font_texto));
                parrafo.Add(new Chunk("LA DERRAMA ", font_texto_bold));
                parrafo.Add(new Chunk("que reúne las condiciones para ser sujeto de crédito de acuerdo con las normas, políticas y procedimientos crediticios de ", font_texto));
                parrafo.Add(new Chunk("LA DERRAMA ", font_texto_bold));
                parrafo.Add(new Chunk(".\n", font_texto));
                addCellText("a", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellParagraph(parrafo, tableContent);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("LA DERRAMA ", font_texto_bold));
                parrafo.Add(new Chunk(" es una institución de servicio previsional y bienestar social que presta, entre otros, el servicio de otorgamiento de créditos sociales a docentes que prestan servicios en los distintos niveles y modalidades del sector educación.\n\n", font_texto));
                addCellText("b", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellParagraph(parrafo, tableContent);

                /******************* OBJETO ***************************/
                addCellText("3. OBJETO.\n\n", font_texto_bold, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT, 2);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Por el presente documento ", font_texto));
                parrafo.Add(new Chunk("LA DERRAMA ", font_texto_bold));
                parrafo.Add(new Chunk("declara haber aprobado la solicitud de crédito social presentada por  ", font_texto));
                parrafo.Add(new Chunk("EL DOCENTE ", font_texto_bold));
                parrafo.Add(new Chunk("para financiar su admisión y matrícula en el programa ofertad por ", font_texto));
                parrafo.Add(new Chunk("LA UNIVERSIDAD ", font_texto_bold));
                parrafo.Add(new Chunk(", según el Convenio de Formación que ", font_texto));
                parrafo.Add(new Chunk("LA DERRAMA ", font_texto_bold));
                parrafo.Add(new Chunk("y  ", font_texto));
                parrafo.Add(new Chunk("EL DOCENTE ", font_texto_bold));
                parrafo.Add(new Chunk("han suscrito.\n", font_texto));

                addCellText("3.1", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellParagraph(parrafo, tableContent);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("EL DOCENTE ", font_texto_bold));
                parrafo.Add(new Chunk("declara haber leído y conocido los términos y condiciones descritos en la Hoja Resumen, que detalla las condiciones del crédito, incluyendo moneda, importe, cronograma de pagos, plazo, tasa de interés, comisiones y gastos. Asimismo, ", font_texto));
                parrafo.Add(new Chunk("EL DOCENTE ", font_texto_bold));
                parrafo.Add(new Chunk("asume la responsabilidad de devolver el capital prestado, intereses y demás conceptos aplicables según lo acordado.\n\n", font_texto));
                addCellText("3.2", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellParagraph(parrafo, tableContent);


                /******************* OPERATIVA ***************************/
                addCellText("4. OPERATIVA.\n\n", font_texto_bold, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT, 2);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("EL DOCENTE ", font_texto_bold));
                parrafo.Add(new Chunk("sólo podrá financiar el importe del programa educativo aludido en el Convenio de Formación celebrado con ", font_texto));
                parrafo.Add(new Chunk("LA DERRAMA", font_texto_bold));
                parrafo.Add(new Chunk(".\n", font_texto));
                addCellText("4.1", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellParagraph(parrafo, tableContent);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Antes de iniciar el proceso de otorgamiento del crédito con fines educativos, ", font_texto));
                parrafo.Add(new Chunk("EL DOCENTE ", font_texto_bold));
                parrafo.Add(new Chunk("debe ser admitido por ", font_texto));
                parrafo.Add(new Chunk("LA UNIVERSIDAD", font_texto_bold));
                parrafo.Add(new Chunk(".\n", font_texto));
                addCellText("4.2", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellParagraph(parrafo, tableContent);

                
                addCellTable(tableContent, table1, Element.ALIGN_TOP, Element.ALIGN_LEFT, new CustomBorder(null, null, null, null));
                /*************************/

                tableContent = new PdfPTable(widths2);
                tableContent.WidthPercentage = 100f;
                tableContent.DefaultCell.UseAscender = true;
                tableContent.DefaultCell.UseDescender = true;

                /******************* MODIFICACIÓN O CANCELACIÓN DEL PROGRAMA ***************************/

                addCellText("5. MODIFICACIÓN O CANCELACIÓN DEL PROGRAMA.\n\n", font_texto_bold, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT, 2);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Si el inicio del programa educativo ofertado por ", font_texto));
                parrafo.Add(new Chunk("LA UNIVERSIDAD ", font_texto_bold));
                parrafo.Add(new Chunk("se cancela o suspende por no alcanzar el cupo mínimo de estudiantes matriculados o por cualquier otro motivo relacionado con el incumplimiento del convenio entre ambas instituciones, ", font_texto));
                parrafo.Add(new Chunk("LA DERRAMA ", font_texto_bold));
                parrafo.Add(new Chunk("se compromete a informar a ", font_texto));
                parrafo.Add(new Chunk("EL DOCENTE ", font_texto_bold));
                parrafo.Add(new Chunk("de manera oportuna, incluyendo cuando la decisión de cancelación se tome hasta el mismo día del inicio del programa.\n", font_texto));
                addCellText("5.1", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellParagraph(parrafo, tableContent);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("EL DOCENTE ", font_texto_bold));
                parrafo.Add(new Chunk("declara conocer que le asiste el derecho de solicitar el extorno del crédito otorgado por ", font_texto));
                parrafo.Add(new Chunk("LA DERRAMA ", font_texto_bold));
                parrafo.Add(new Chunk("ante la cancelación o suspensión del programa educativo.\n", font_texto));
                addCellText("5.2", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellParagraph(parrafo, tableContent);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("De igual forma, ", font_texto));
                parrafo.Add(new Chunk("EL DOCENTE ", font_texto_bold));
                parrafo.Add(new Chunk("puede solicitar la anulación del crédito otorgado antes de que se debite la primera cuota correspondiente.\n\n", font_texto));
                addCellText("5.3", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellParagraph(parrafo, tableContent);

                /******************* RESPONSABILIDADES ***************************/

                addCellText("6. RESPONSABILIDADES.\n\n", font_texto_bold, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT, 2);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("LA DERRAMA ", font_texto_bold));
                parrafo.Add(new Chunk("no asume responsabilidad alguna sobre la gestión de admisión ni matrícula realizada por ", font_texto));
                parrafo.Add(new Chunk("LA UNIVERSIDAD. \n", font_texto_bold));                
                addCellText("6.1", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellParagraph(parrafo, tableContent);
                //MMUCHA
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("EL DOCENTE ", font_texto_bold));
                parrafo.Add(new Chunk("acepta que la presentación de los requisitos ", font_texto));
                parrafo.Add(new Chunk("para el proceso de admisión supone también la ", font_texto));
                parrafo.Add(new Chunk("autorización para que, en caso sea admitido por ", font_texto));
                parrafo.Add(new Chunk("LA UNIVERSIDAD, ", font_texto_bold));
                parrafo.Add(new Chunk("LA DERRAMA ", font_texto_bold));
                parrafo.Add(new Chunk("pueda evaluar el otorgamiento del crédito,para que por último sea ", font_texto));
                parrafo.Add(new Chunk("LA UNIVERSIDAD ", font_texto_bold));
                parrafo.Add(new Chunk("quien realice el proceso de matrícula en su nombre, ", font_texto));
                parrafo.Add(new Chunk("sin que se le requiera un nuevo consentimiento para ello. ", font_texto));
                parrafo.Add(new Chunk("Es decir, una vez realizada la postulación, si ", font_texto));
                parrafo.Add(new Chunk("EL DOCENTE ", font_texto_bold));
                parrafo.Add(new Chunk("es admitido, y acepta el financiamiento, será matriculado en el programa.\n\n", font_texto));
                addCellText("6.2", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellParagraph(parrafo, tableContent);

                /******************* DESISTIMIENTO/ABANDONO. ***************************/
                addCellText("7. DESISTIMIENTO/ABANDONO.\n\n", font_texto_bold, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT, 2);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("EL DOCENTE ", font_texto_bold));
                parrafo.Add(new Chunk("podrá desistir del proceso de admisión hasta tres días hábiles, antes de la matrícula, siempre que no se haya generado ningún compromiso económico asociado al programa.\n", font_texto));
                addCellText("7.1", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellParagraph(parrafo, tableContent);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Vencido dicho plazo, ", font_texto));
                parrafo.Add(new Chunk("LA DERRAMA ", font_texto_bold));
                parrafo.Add(new Chunk("procederá con el descuento regular por la operación bajo la modalidad ", font_texto));
                parrafo.Add(new Chunk("financiamiento con fines educativos", font_texto_cursiva));
                parrafo.Add(new Chunk(".", font_texto));
                addCellText("7.2", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellParagraph(parrafo, tableContent);

                parrafo = new Paragraph();
                
                parrafo.Add(new Chunk("En el caso  ", font_texto));
                parrafo.Add(new Chunk("EL DOCENTE ", font_texto_bold));
                parrafo.Add(new Chunk("abandone el programa educativo, esta decisión no interfiere en el acuerdo inicial ni en el compromiso de pago suscrito en el contrato de crédito. La deuda contraída por ", font_texto));
                parrafo.Add(new Chunk("EL DOCENTE ", font_texto_bold));
                parrafo.Add(new Chunk("no se extingue en ninguna circunstancia.\n\n", font_texto));
                addCellText("7.3", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellParagraph(parrafo, tableContent);

                


                addCellTable(tableContent, table2, Element.ALIGN_TOP, Element.ALIGN_LEFT, new CustomBorder(null, null, null, null));
                /******************* agregando la tabla de la primera página ******************/
                float[] columnWidthsx = { 3, 0.3f, 3 };
                PdfPTable table = new PdfPTable(columnWidthsx);
                table.WidthPercentage = 100f;
                table.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;


                PdfPCell cell = new PdfPCell(table1);
                cell.Border = PdfPCell.NO_BORDER;
                table.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                table.AddCell(cell);

                cell = new PdfPCell(table2);
                cell.Border = PdfPCell.NO_BORDER;
                table.AddCell(cell);

                document.Add(table);
                document.NewPage();


                table1 = new PdfPTable(columnWidths);
                table1.WidthPercentage = 100f;
                table1.DefaultCell.UseAscender = true;
                table1.DefaultCell.UseDescender = true;
                table2 = new PdfPTable(columnWidths);

                table = new PdfPTable(columnWidthsx);
                table.WidthPercentage = 100f;
                table.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;

                tableContent = new PdfPTable(widths2);
                tableContent.WidthPercentage = 100f;
                tableContent.DefaultCell.UseAscender = true;
                tableContent.DefaultCell.UseDescender = true;


                /******************* DESISTIMIENTO/ABANDONO. ***************************/
                addCellText("8. DOCUMENTOS CONTRACTUALES ADICIONALES.\n\n", font_texto_bold, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT, 2);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("EL DOCENTE ", font_texto_bold));
                parrafo.Add(new Chunk("deberá suscribir una solicitud de crédito, así como también un ", font_texto));
                parrafo.Add(new Chunk("Contrato de Crédito ", font_texto_cursiva));
                parrafo.Add(new Chunk("y sus documentos anexos (", font_texto));
                parrafo.Add(new Chunk("La presente Adenda de crédito, convenio de formación", font_texto_cursiva));
                parrafo.Add(new Chunk("), que forman parte integral del contrato con ", font_texto));
                parrafo.Add(new Chunk("LA DERRAMA ", font_texto_bold));
                parrafo.Add(new Chunk(", por el importe del programa educativo y por el plazo que ambas partes acuerden previamente, sometiéndose a los términos y condiciones que se establecen en dicho contrato.\n\n", font_texto));
                addCellText("8.1", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                addCellParagraph(parrafo, tableContent);


                /******************* DESISTIMIENTO/ABANDONO. ***************************/
                addCellText("9. DECLARACIONES.\n\n", font_texto_bold, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT, 2);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("EL DOCENTE ", font_texto_bold));
                parrafo.Add(new Chunk("declara expresamente que:\n\n", font_texto));
                addCellParagraph(parrafo, tableContent, 2);

                parrafo = new Paragraph();
                addCellText("(i)", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo.Add(new Chunk("La elección del producto educativo ha sido realizada de forma directa y autónoma.\n", font_texto));
                addCellParagraph(parrafo, tableContent);

                parrafo = new Paragraph();
                addCellText("(ii)", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo.Add(new Chunk("Conoce los estatutos y reglamentos de ", font_texto));
                parrafo.Add(new Chunk("LA UNIVERSIDAD ", font_texto_bold));
                parrafo.Add(new Chunk("sobre el programa educativo del que formará parte.\n", font_texto));
                addCellParagraph(parrafo, tableContent);

                parrafo = new Paragraph();
                addCellText("(iii)", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo.Add(new Chunk("LA DERRAMA ", font_texto_bold));
                parrafo.Add(new Chunk("ha cumplido con proporcionarle, previamente a la suscripción del presente documento, toda la información para tomar una decisión adecuadamente informada;", font_texto));
                addCellParagraph(parrafo, tableContent);

                parrafo = new Paragraph();
                addCellText("(iv)", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo.Add(new Chunk("La deuda generada por el crédito se regirá por las disposiciones contenidas en este documento y en el Contrato de Crédito; y", font_texto));
                addCellParagraph(parrafo, tableContent);

                parrafo = new Paragraph();
                addCellText("(v)", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo.Add(new Chunk("Ha recibido una copia del presente documento al momento de su firma.\n\n", font_texto));
                addCellParagraph(parrafo, tableContent);

                if (facial)
                {
                    addCellTable(getTableFirmaBiometrica(credito), tableContent, Element.ALIGN_CENTER, Element.ALIGN_CENTER, null, 2);
                }
                else
                {
                    addCellTable(getTableFirmaManual(credito.ASODNI), tableContent, Element.ALIGN_CENTER, Element.ALIGN_CENTER, null, 2);
                }

                addCellTable(tableContent, table1, Element.ALIGN_TOP, Element.ALIGN_LEFT, new CustomBorder(null, null, null, null));



                cell = new PdfPCell(table1);
                cell.Border = PdfPCell.NO_BORDER;
                table.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                table.AddCell(cell);

                cell = new PdfPCell(table2);
                cell.Border = PdfPCell.NO_BORDER;
                table.AddCell(cell);
                document.Add(table);

                document.Close();
            }
            catch(Exception ex)
            {

            }
            return outputStream;
        }


        private PdfPTable getTableFirmaManual(String dni)
        {
            float[] column_widths = { 1 };
            PdfPTable table = new PdfPTable(column_widths);
            table.WidthPercentage = 100f;
            table.DefaultCell.UseAscender = true;
            table.DefaultCell.UseDescender = true;

            PdfPCell cell = new PdfPCell();
            cell.Border = PdfPCell.NO_BORDER;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            cell.HorizontalAlignment = Element.ALIGN_RIGHT;
            cell.FixedHeight = 55;
            cell.CellEvent = new CustomBorder(null, null, null, solid);
            table.AddCell(cell);

            cell = new PdfPCell(new Phrase("Firma del Cliente\nDNI:" + dni, font_texto));
            cell.Border = PdfPCell.NO_BORDER;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.CellEvent = new CustomBorder(null, null, null, null);
            table.AddCell(cell);

            return table;
        }

        private PdfPTable getTableFirmaBiometrica(CreditoEntity credito)
        {
            Font font_texto_firma = FontFactory.GetFont("Arial", 10F, Font.NORMAL);
            Font font_texto_firma_negrita = FontFactory.GetFont("Arial", 10F, Font.BOLD);

            float[] column_widths = { 3, 1 };
            PdfPTable table_imagen = new PdfPTable(column_widths);
            table_imagen.WidthPercentage = 100f;
            table_imagen.DefaultCell.UseAscender = true;
            table_imagen.DefaultCell.UseDescender = true;

            PdfPCell cell = new PdfPCell(new Phrase("FIRMA ELECTRÓNICA", font_texto_firma_negrita));
            cell.Border = PdfPCell.NO_BORDER;
            cell.CellEvent = new CustomBorder(solid, null, solid, null);
            table_imagen.AddCell(cell);


            if (credito.FOTO != null)
            {
                Image image = Image.GetInstance(credito.FOTO);
                image.ScaleToFit(50, 200);
                cell = new PdfPCell(image);
            }
            else
            {
                cell = new PdfPCell();
            }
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

            return table_imagen;
        }
    }
}