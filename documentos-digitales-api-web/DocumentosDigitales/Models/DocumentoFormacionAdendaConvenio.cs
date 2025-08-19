using iTextSharp.text;
using iTextSharp.text.pdf;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class DocumentoFormacionAdendaConvenio: DocumentoGenerico
    {
        public MemoryStream crear() {
            MemoryStream outputStream = new MemoryStream();
            Document document = new Document(PageSize.A4);
            try
            {
                document.SetMargins(20, 20, 15, 15);
                PdfWriter writer = PdfWriter.GetInstance(document, outputStream);
                HeaderPAPageEvent pageEvent = new HeaderPAPageEvent();
                writer.PageEvent = pageEvent;
                document.Open();

                /**********************************************************************/
                Paragraph parrafo = null;
                parrafo = new Paragraph("ADENDA\nDEL CONTRATO DE CRÉDITO\nPARA EL CONVENIO FORMACIÓN", font_titulo);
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

                parrafo.Add(new Chunk("1. OPERATIVA.\n\n", font_texto_bold));
                parrafo.Add(new Chunk("Por el presente documento el DOCENTE instruye a DERRAMA para que emita órdenes de pago en su nombre y representación, respecto a las obligaciones (en adelante las Obligaciones), detalladas en la ", font_texto));
                parrafo.Add(new Chunk("“Autorización de Desembolso a Persona Jurídica”", font_texto_cursiva));
                parrafo.Add(new Chunk(" que figura en el anverso del presente documento (en adelante, la Autorización), hasta por el importe que DERRAMA haya aprobado. DERRAMA se limitará a emitir las órdenes de pago por los importes de las Obligaciones.\n\n", font_texto));
                parrafo.Add(new Chunk("El DOCENTE sólo podrá financiar cualquiera de los programas educativos que haya sido oficializado por la DERRAMA en sus diversos canales de comunicación.\n", font_texto));
                parrafo.Add(new Chunk("Antes de iniciar el proceso de otorgamiento del crédito con fines educativo, el DOCENTE debe ser admitido por la ENTIDAD DE EDUCACIÓN SUPERIOR.\n\n", font_texto));

                parrafo.Add(new Chunk("2. RESPONSABILIDAD.\n\n", font_texto_bold));
                parrafo.Add(new Chunk("En caso de no concretarse el inicio del programa educativo, debido que la INSTITUCIÓN DE EDUCACIÓN SUPERIOR suspendió el programa educativo por el incumplimiento del convenio entre ambas instituciones, es responsabilidad de DERRAMA informar de forma oportuna al DOCENTE.\n\n", font_texto));
                parrafo.Add(new Chunk("Al DOCENTE declara conocer que le asiste el derecho de solicitar el extorno del crédito otorgado por DERRAMA, ante la cancelación del programa educativo por suspensión del convenio, dentro de los diez días útiles posteriores. De igual forma, EL DOCENTE puede solicitar la anulación del crédito antes de que se debite la primera cuota del mismo.\n\n", font_texto));

                parrafo.Add(new Chunk("3. ÓRDENES DE PAGO / DESEMBOLSO.\n\n", font_texto_bold));
                parrafo.Add(new Chunk("DERRAMA emitirá órdenes de pago a nombre de persona jurídica, es decir la INSTITUCION DE EDUCACIÓN SUPERIOR, registrada en la Autorización de desembolso, por el importe del precio convenio del programa educativo, indicado en el documento por el DOCENTE. El pago se realizará por representación a la INSTITUCIÓN DE EDUCACIÓN SUPERIOR según indica la autorización firmada por el DOCENTE para cumplir con las Obligaciones. El desembolso se realizará según el tipo de contrato de convenio entre DERRAMA y la ENTIDAD DE EDUCACIÓN SUPERIOR; desembolso directo o al finalizar la campaña de promoción y captación del programa educativo.\n\n", font_texto));

                //parrafo.Alignment = Element.ALIGN_JUSTIFIED;

                PdfPCell cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                
                table1.AddCell(cell);

                /*************************/

                parrafo = new Paragraph("4. DESISTIMIENTO/ABANDONO.\n\n", font_texto_bold);
                parrafo.Add(new Chunk("En el supuesto que el DOCENTE desista de ser matriculado en el programa educativo, este tiene un plazo de 30 días calendario o hasta antes de la fecha de matrícula para solicitar la anulación del crédito que ya ha sido otorgado. Vencido dicho plazo, DERRAMA procederá con el descuento regular por la operación bajo la modalidad ", font_texto));
                parrafo.Add(new Chunk("financiamiento con fines educativos", font_texto_cursiva));
                parrafo.Add(new Chunk(". En el caso el DOCENTE abandone el programa educativo, esta decisión no interfiere en el acuerdo inicial y compromiso de pago suscrito en el contrato de crédito. En ningún supuesto la deuda contraída por EL DOCENTE se extingue.\n\n", font_texto));

                parrafo.Add(new Chunk("5. DOCUMENTOS CONTRACTUALES ADICIONALES.\n\n", font_texto_bold));
                parrafo.Add(new Chunk("El DOCENTE deberá suscribir una solicitud de crédito, así como también un ", font_texto));
                parrafo.Add(new Chunk("Contrato de Crédito", font_texto_cursiva));
                parrafo.Add(new Chunk(" y sus documentos anexos (Adenda de crédito, ", font_texto));
                parrafo.Add(new Chunk("Autorización de desembolso a persona jurídica, términos y condiciones de convenio", font_texto_cursiva));
                parrafo.Add(new Chunk("), que forman parte integral del contrato con DERRAMA, por el importe de las Obligaciones y por el plazo que ambas partes acuerden previamente a la emisión de las órdenes de pago/desembolso, sometiéndose a los términos y condiciones que se establecen en dicho contrato. En caso de no concretarse la operación de cancelación de las Obligaciones dentro del plazo previsto por causa no atribuible a DERRAMA, el contrato quedará resuelto sin responsabilidad para DERRAMA.\n\n", font_texto));

                parrafo.Add(new Chunk("6. DECLARACIONES.\n\n", font_texto_bold));
                parrafo.Add(new Chunk("El DOCENTE declara expresamente que:\n\n", font_texto));
                parrafo.Add(new Chunk("i) la elección del producto materia de adquisición ha sido efectuada directa y exclusivamente por él mismo.\r\nii) DERRAMA ha cumplido con proporcionarle, previamente a la suscripción del presente documento, toda la información necesaria sobre las características, términos y condiciones de la operación materia del presente documento, la misma que le ha permitido tomar una decisión adecuadamente informada; iii) la deuda que se genere a favor de DERRAMA como resultado de financiamiento del programa educativo y de las Obligaciones, se regirá por las disposiciones contenidas en el presente documento y en el ", font_texto));
                parrafo.Add(new Chunk("Contrato de Crédito", font_texto_cursiva));
                parrafo.Add(new Chunk("; y iv) haber recibido una copia del presente documento al momento de la suscripción del mismo.", font_texto));


                PdfPTable table2 = new PdfPTable(columnWidths);
                table2.WidthPercentage = 100f;
                table2.DefaultCell.UseAscender = true;
                table2.DefaultCell.UseDescender = true;
                table2.DefaultCell.Padding = 4;

                //parrafo.Alignment = Element.ALIGN_JUSTIFIED;

                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;


                table2.AddCell(cell);

                /******************* agregando la tabla de la primera página ******************/
                float[] columnWidthsx = { 3, 0.3f, 3 };
                PdfPTable table = new PdfPTable(columnWidthsx);
                table.WidthPercentage = 100f;
                table.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;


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
    }
}