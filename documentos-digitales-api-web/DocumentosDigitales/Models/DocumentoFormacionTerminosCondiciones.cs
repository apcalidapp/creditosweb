using iTextSharp.text;
using iTextSharp.text.pdf;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class DocumentoFormacionTerminosCondiciones: DocumentoGenerico
    {
        public MemoryStream crear() {
            MemoryStream outputStream = new MemoryStream();
            Document document = new Document(PageSize.A4);
            try {
                LineDash solid = new SolidLine();
                solid.setLineaWidth(0.5f);

                Font font_titulo = FontFactory.GetFont("Helvetica", 11F, Font.BOLD);
                Font font_texto = FontFactory.GetFont("Helvetica", 10F, Font.NORMAL);
                Font font_texto_bold = FontFactory.GetFont("Helvetica", 10F, Font.BOLD);

                Font font_table_header = FontFactory.GetFont("Helvetica", 9F, Font.BOLD);
                Font font_table_cell = FontFactory.GetFont("Helvetica", 7F, Font.NORMAL);

                document.SetMargins(20, 20, 15, 15);
                PdfWriter writer = PdfWriter.GetInstance(document, outputStream);
                HeaderPAPageEvent pageEvent = new HeaderPAPageEvent();
                writer.PageEvent = pageEvent;
                document.Open();

                Paragraph parrafo = null;

                parrafo = new Paragraph("TÉRMINOS Y CONDICIONES CONVENIO FORMACIÓN", font_titulo);
                parrafo.Alignment = Element.ALIGN_CENTER;
                parrafo.SpacingBefore = 20;
                document.Add(parrafo);

                /************************ I.	INTRODUCCIÓN  ***************************/
                parrafo = new Paragraph("I.     INTRODUCCIÓN", font_texto_bold);
                parrafo.Alignment = Element.ALIGN_LEFT;
                parrafo.SpacingBefore = 20;
                document.Add(parrafo);

                parrafo = new Paragraph("El presente documento establece los términos y condiciones aplicables al servicio de financiamiento para fines educativos que ", font_texto);
                parrafo.Add(new Chunk("DERRAMA MAGISTERIAL", font_texto_bold));
                parrafo.Add(new Chunk(" ofrece al ", font_texto));
                parrafo.Add(new Chunk("DOCENTE", font_texto_bold));
                parrafo.Add(new Chunk(", quien acepta estas condiciones al momento de suscribir los acuerdos contenido en la Cláusula Sétima del presente documento.", font_texto));
                parrafo.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo.SpacingBefore = 10;
                document.Add(parrafo);

                /************************ II.	IDENTIFICACIÓN DE LAS PARTES ***************************/
                parrafo = new Paragraph("II.    IDENTIFICACIÓN DE LAS PARTES", font_texto_bold);
                parrafo.Alignment = Element.ALIGN_LEFT;
                parrafo.SpacingBefore = 20;
                document.Add(parrafo);

                parrafo = new Paragraph("La aceptación de los presentes términos y condiciones representa el consentimiento expreso del titular para la recopilación de sus datos personales y para su tratamiento para los fines específicos que motivaron su recopilación.", font_texto);
                parrafo.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo.SpacingBefore = 10;
                document.Add(parrafo);

                /************************ III.	OPERATIVA ***************************/
                parrafo = new Paragraph("III.   OPERATIVA", font_texto_bold);
                parrafo.Alignment = Element.ALIGN_LEFT;
                parrafo.SpacingBefore = 20;
                document.Add(parrafo);

                parrafo = new Paragraph("3.1 A través del presente documento, EL DOCENTE instruye a DERRAMA para que emita órdenes de pago en su nombre y representación respecto a las obligaciones (en adelante, las \"Obligaciones\") detalladas en la \"Autorización de Desembolso a Persona Jurídica\" que figura en el anverso del presente documento (en adelante, la \"Autorización\"), hasta por el importe que DERRAMA haya aprobado. DERRAMA se limitará a emitir las órdenes de pago por los importes de las Obligaciones.", font_texto);
                parrafo.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo.SpacingBefore = 10;
                document.Add(parrafo);

                parrafo = new Paragraph("3.2 EL DOCENTE podrá financiar únicamente aquellos programas educativos con las INSTITUCIONES DE EDUCACIÓN SUPERIOR que hayan sido oficialmente acreditados por DERRAMA a través de sus diversos canales de comunicación.", font_texto);
                parrafo.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo.SpacingBefore = 10;
                document.Add(parrafo);

                parrafo = new Paragraph("3.3 Antes de iniciar el proceso de otorgamiento del crédito con fines educativos, EL DOCENTE debe ser admitido por la INSTITUCIÓN DE EDUCACIÓN SUPERIOR.", font_texto);
                parrafo.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo.SpacingBefore = 10;
                document.Add(parrafo);

                /************************ IV.	RESPONSABILIDADES ***************************/
                parrafo = new Paragraph("IV.    RESPONSABILIDADES", font_texto_bold);
                parrafo.Alignment = Element.ALIGN_LEFT;
                parrafo.SpacingBefore = 20;
                document.Add(parrafo);

                parrafo = new Paragraph("4.1 EL DOCENTE reconoce y acepta que la elección del PROGRAMA EDUCATIVO ha sido realizada de manera directa y exclusiva por él. Asimismo, manifiesta conocer que DERRAMA MAGISTERIAL actúa únicamente como entidad financiera y que la responsabilidad sobre la calidad, idoneidad y entrega de los servicios educativos recae exclusivamente en la INSTITUCIÓN DE EDUCACIÓN SUPERIOR, la cual debe operar conforme a sus estatutos y/o reglamentos internos.", font_texto);
                parrafo.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo.SpacingBefore = 10;
                document.Add(parrafo);

                parrafo = new Paragraph("4.2 EL DOCENTE reconoce que la INSTITUCIÓN DE EDUCACIÓN SUPERIOR se encargará de informarle sobre el inicio del ciclo académico y cualquier modificación relevante. Asimismo, EL DOCENTE se compromete a dirigir cualquier reclamo relacionado con el servicio educativo adquirido exclusivamente a la INSTITUCIÓN DE EDUCACIÓN SUPERIOR.", font_texto);
                parrafo.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo.SpacingBefore = 10;
                document.Add(parrafo);

                parrafo = new Paragraph("4.3 DERRAMA MAGISTERIAL no asumirá responsabilidad alguna en los siguientes casos:", font_texto);
                parrafo.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo.SpacingBefore = 10;
                document.Add(parrafo);

                float[] columnWidths = { 0.05f,0.95f };
                PdfPTable table = new PdfPTable(columnWidths);
                table.WidthPercentage = 100f;
                table.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;

                addCellText("(i)", font_texto, table, Element.ALIGN_LEFT, Element.ALIGN_LEFT);
                addCellText("Por el cumplimiento del calendario académico establecido para el programa educativo, desde la matrícula hasta la entrega de los certificados correspondientes por parte de la INSTITUCIÓN DE EDUCACIÓN SUPERIOR.", font_texto, table, Element.ALIGN_LEFT, Element.ALIGN_LEFT);
                addCellText("(ii)", font_texto, table, Element.ALIGN_LEFT, Element.ALIGN_LEFT);
                addCellText("Por la calidad e idoneidad de los programas educativos impartidos por la INSTITUCIÓN DE EDUCACIÓN SUPERIOR.", font_texto, table, Element.ALIGN_LEFT, Element.ALIGN_LEFT);
                addCellText("(iii)", font_texto, table, Element.ALIGN_LEFT, Element.ALIGN_LEFT);
                addCellText("Por el incumplimiento de los reglamentos internos de la INSTITUCIÓN DE EDUCACIÓN SUPERIOR por parte de EL DOCENTE.", font_texto, table, Element.ALIGN_LEFT, Element.ALIGN_LEFT);
                addCellText("(iv)", font_texto, table, Element.ALIGN_LEFT, Element.ALIGN_LEFT);
                addCellText("Por cursos que el DOCENTE desapruebe en el programa educativo.", font_texto, table, Element.ALIGN_LEFT, Element.ALIGN_LEFT);
                addCellText("(v)", font_texto, table, Element.ALIGN_LEFT, Element.ALIGN_LEFT);
                addCellText("Por el retiro de cursos que el DOCENTE realice en el programa educativo.", font_texto, table, Element.ALIGN_LEFT, Element.ALIGN_LEFT);
                addCellText("(vi)", font_texto, table, Element.ALIGN_LEFT, Element.ALIGN_LEFT);
                addCellText("Por el abandono del programa educativo por decisión unilateral de EL DOCENTE.", font_texto, table, Element.ALIGN_LEFT, Element.ALIGN_LEFT);
                addCellText("(vii)", font_texto, table, Element.ALIGN_LEFT, Element.ALIGN_LEFT);
                addCellText("Por costos adicionales al cumplimiento regular del programa educativo que imponga la INSTITUCIÓN DE EDUCACIÓN SUPERIOR que no esté en el alcance del convenio.", font_texto, table, Element.ALIGN_LEFT, Element.ALIGN_LEFT);
                addCellText("(viii)", font_texto, table, Element.ALIGN_LEFT, Element.ALIGN_LEFT);
                addCellText("Por la gestión de certificaciones y títulos que no esté en el alcance del convenio CON LA INSTITUCIÓN DE EDUCACIÓN SUPERIOR.", font_texto, table, Element.ALIGN_LEFT, Element.ALIGN_LEFT);
                document.Add(table);

                /************************ V.	OBLIGACIONES ***************************/
                parrafo = new Paragraph("\nV.     OBLIGACIONES", font_texto_bold);
                parrafo.Alignment = Element.ALIGN_LEFT;
                parrafo.SpacingBefore = 20;
                document.Add(parrafo);

                parrafo = new Paragraph("5.1 EL DOCENTE se obliga a completar el proceso de admisión, presentando la documentación requerida de manera oportuna para garantizar una admisión exitosa. En caso de que surjan imprevistos que impidan el cumplimiento de lo indicado, EL DOCENTE deberá informar a DERRAMA de forma inmediata para completar el proceso correspondiente.", font_texto);
                parrafo.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo.SpacingBefore = 10;
                document.Add(parrafo);

                parrafo = new Paragraph("5.2 Es obligación de EL DOCENTE cumplir con los estatutos y reglamentos de la INSTITUCIÓN DE EDUCACIÓN SUPERIOR para recibir el programa educativo de manera continua y completa.", font_texto);
                parrafo.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo.SpacingBefore = 10;
                document.Add(parrafo);

                parrafo = new Paragraph("5.3 Es obligación de EL DOCENTE realizar todas las gestiones de certificación y/o titulación que amerite el programa de educación superior y el convenio.", font_texto);
                parrafo.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo.SpacingBefore = 10;
                document.Add(parrafo);

                /************************ VI.	ABANDONO Y DESISTIMIENTO DEL CURSO ***************************/
                parrafo = new Paragraph("VI.    ABANDONO Y DESISTIMIENTO DEL CURSO", font_texto_bold);
                parrafo.Alignment = Element.ALIGN_LEFT;
                parrafo.SpacingBefore = 20;
                document.Add(parrafo);

                parrafo = new Paragraph("6.1 En el supuesto de que EL DOCENTE decida desistirse de ser matriculado en el programa educativo, este deberá solicitar la anulación del crédito otorgado dentro de un plazo de 30 días calendario o hasta antes de la fecha de matrícula. Vencido dicho plazo, DERRAMA procederá con el descuento regular por la operación bajo la modalidad de financiamiento con fines educativos.", font_texto);
                parrafo.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo.SpacingBefore = 10;
                document.Add(parrafo);

                parrafo = new Paragraph("6.2 En caso de que EL DOCENTE decida abandonar el programa educativo una vez iniciado, deberá hacerlo conforme a las normas y procedimientos establecidos por la INSTITUCIÓN DE EDUCACIÓN SUPERIOR. Cualquier devolución aplicable será resuelta por la misma INSTITUCIÓN DE EDUCACIÓN SUPERIOR. Esta decisión no afectará el acuerdo inicial ni el compromiso de pago estipulado en el contrato de crédito. Si EL DOCENTE abandona el programa educativo, esta decisión no afectará el acuerdo inicial ni el compromiso de pago estipulado en el contrato de crédito, manteniéndose la deuda vigente.", font_texto);
                parrafo.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo.SpacingBefore = 10;
                document.Add(parrafo);

                /************************ VII.	DOCUMENTOS CONTRACTUALES ADICIONALES ***************************/
                parrafo = new Paragraph("VII.   DOCUMENTOS CONTRACTUALES ADICIONALES", font_texto_bold);
                parrafo.Alignment = Element.ALIGN_LEFT;
                parrafo.SpacingBefore = 20;
                document.Add(parrafo);

                parrafo = new Paragraph("7.1 EL DOCENTE deberá suscribir una solicitud de crédito, así como un Contrato de Crédito y sus documentos anexos (Adenda de crédito, Autorización de desembolso a persona jurídica, términos y condiciones del convenio), que formarán parte integral del contrato con DERRAMA, por el importe de las Obligaciones y por el plazo que ambas partes acuerden previamente a la emisión de las órdenes de pago/desembolso.", font_texto);
                parrafo.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo.SpacingBefore = 10;
                document.Add(parrafo);

                parrafo = new Paragraph("7.2 En caso de no concretarse la operación de cancelación de las Obligaciones dentro del plazo previsto por causa no atribuible a DERRAMA, el contrato quedará resuelto sin responsabilidad alguna para DERRAMA.", font_texto);
                parrafo.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo.SpacingBefore = 10;
                document.Add(parrafo);

                /************************ VIII. DECLARACIONES ***************************/
                parrafo = new Paragraph("VIII.  DECLARACIONES", font_texto_bold);
                parrafo.Alignment = Element.ALIGN_LEFT;
                parrafo.SpacingBefore = 20;
                document.Add(parrafo);

                parrafo = new Paragraph("8.1 EL DOCENTE declara expresamente que:", font_texto);
                parrafo.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo.SpacingBefore = 10;
                document.Add(parrafo);

                
                table = new PdfPTable(columnWidths);
                table.WidthPercentage = 100f;
                table.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;

                addCellText("a.", font_texto, table, Element.ALIGN_LEFT, Element.ALIGN_LEFT);
                addCellText("La elección del producto objeto de adquisición ha sido efectuada de manera directa y exclusiva por él.", font_texto, table, Element.ALIGN_LEFT, Element.ALIGN_LEFT);
                addCellText("b.", font_texto, table, Element.ALIGN_LEFT, Element.ALIGN_LEFT);
                addCellText("DERRAMA ha cumplido con proporcionarle, previamente a la suscripción del presente documento, toda la información necesaria sobre las características, términos y condiciones de la operación materia del presente documento, lo que le ha permitido tomar una decisión debidamente informada.", font_texto, table, Element.ALIGN_LEFT, Element.ALIGN_LEFT);
                addCellText("c.", font_texto, table, Element.ALIGN_LEFT, Element.ALIGN_LEFT);
                addCellText("La deuda que se genere a favor de DERRAMA como resultado del financiamiento del programa educativo y de las Obligaciones se regirá por las disposiciones contenidas en el presente documento y en el Contrato de Crédito.", font_texto, table, Element.ALIGN_LEFT, Element.ALIGN_LEFT);
                addCellText("d.", font_texto, table, Element.ALIGN_LEFT, Element.ALIGN_LEFT);
                addCellText("Ha recibido una copia del presente documento al momento de la firma del mismo.", font_texto, table, Element.ALIGN_LEFT, Element.ALIGN_LEFT);
                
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