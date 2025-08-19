using iTextSharp.text;
using iTextSharp.text.pdf;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class DocumentoFormacionTerminosCondicionesV3: DocumentoGenerico
    {
        public MemoryStream crear(CreditoEntity credito, bool facial = false) {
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

                document.SetMargins(40, 40, 20, 20);
                PdfWriter writer = PdfWriter.GetInstance(document, outputStream);
                HeaderPAPageEvent pageEvent = new HeaderPAPageEvent();
                writer.PageEvent = pageEvent;
                document.Open();

                Paragraph parrafo = null;

                float[] widths2 = { 0.05f, 0.95f };
                PdfPTable tableContent = new PdfPTable(widths2);
                tableContent.WidthPercentage = 100f;
                tableContent.DefaultCell.UseAscender = true;
                tableContent.DefaultCell.UseDescender = true;


                parrafo = new Paragraph("TÉRMINOS Y CONDICIONES DEL CONVENIO FORMACIÓN", font_titulo);
                parrafo.Alignment = Element.ALIGN_CENTER;
                parrafo.SpacingBefore = 20;
                document.Add(parrafo);

                /************************ I.	INTRODUCCIÓN  ***************************/
                addCellText("I. INTRODUCCIÓN\n\n", font_texto_bold, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT, 2);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("El presente documento establece los términos y condiciones aplicables al convenio de formación que se celebra entre la ", font_texto));
                parrafo.Add(new Chunk("DERRAMA MAGISTERIAL (en adelante “LA DERRAMA”) ", font_texto_bold));
                parrafo.Add(new Chunk("y ", font_texto));
                parrafo.Add(new Chunk("EL DOCENTE ", font_texto_bold));
                parrafo.Add(new Chunk(", quien acepta estas condiciones al momento de suscribir el mismo.\n\n", font_texto));
                addCellParagraph(parrafo, tableContent, 2);


                /************************ II.	ANTECENDENTS  ***************************/
                addCellText("II. ANTECEDENTES\n\n", font_texto_bold, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT, 2);
                
                addCellText("2.1", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("La Derrama Magisterial (en adelante, “", font_texto));
                parrafo.Add(new Chunk("LA DERRAMA", font_texto_bold));
                parrafo.Add(new Chunk("”) y la Universidad Pedagógica Nacional (en adelante, “", font_texto));
                parrafo.Add(new Chunk("LA UNIVERSIDAD ", font_texto_bold));
                parrafo.Add(new Chunk("”), suscribieron un Convenio Marco de Cooperación Interinstitucional que involucró a LA UNIVERSIDAD, la Internacional de la Educación, el Sindicato Unitario de Trabajadores en la Educación del Perú y ", font_texto));
                parrafo.Add(new Chunk("LA DERRAMA", font_texto_bold));
                parrafo.Add(new Chunk(".\n", font_texto));
                addCellParagraph(parrafo, tableContent);

                addCellText("2.2", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Posteriormente, en ese contexto se suscribió un Convenio Específico destinado a profundizar las acciones de cooperación entre ", font_texto));
                parrafo.Add(new Chunk("LA DERRAMA ", font_texto_bold));
                parrafo.Add(new Chunk("y ", font_texto));
                parrafo.Add(new Chunk("LA UNIVERSIDAD", font_texto_bold));
                parrafo.Add(new Chunk(", el mismo que hace posible la celebración del presente Convenio de Formación que involucra a  ", font_texto));
                parrafo.Add(new Chunk("EL DOCENTE", font_texto_bold));
                parrafo.Add(new Chunk(".\n\n", font_texto));
                addCellParagraph(parrafo, tableContent);
                //MMUCHA
                /************************ III.	OBJETO  ***************************/
                addCellText("III. OBJETO\n\n", font_texto_bold, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT, 2);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Por medio del presente convenio suscrito entre ", font_texto));
                parrafo.Add(new Chunk("EL DOCENTE ", font_texto_bold));
                parrafo.Add(new Chunk("y ", font_texto));
                parrafo.Add(new Chunk("LA DERRAMA ", font_texto_bold));
                parrafo.Add(new Chunk(", el primero manifiesta su voluntad de postular al programa educativo ofertado por ", font_texto_bold));
                parrafo.Add(new Chunk("LA UNIVERSIDAD", font_texto_bold));
                parrafo.Add(new Chunk(", y acepta los términos y condiciones que se establecen en el presente documento y los documentos contractuales adicionales señalados en el apartado IX.\n\n", font_texto));
                addCellParagraph(parrafo, tableContent, 2);

                /************************ IV.	ALCANCES  ***************************/
                addCellText("IV. ALCANCES\n\n", font_texto_bold, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT, 2);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("El convenio de formación celebrado entre ", font_texto));
                parrafo.Add(new Chunk("LA DERRAMA ", font_texto_bold));
                parrafo.Add(new Chunk("y ", font_texto));
                parrafo.Add(new Chunk("EL DOCENTE ", font_texto_bold));
                parrafo.Add(new Chunk("incluye los costos correspondientes a lo siguiente:\n\n", font_texto));
                addCellParagraph(parrafo, tableContent, 2);

                addCellText("•", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Matrícula y admisión al programa ofertado por ", font_texto));
                parrafo.Add(new Chunk("LA UNIVERSIDAD", font_texto_bold));
                parrafo.Add(new Chunk(".\n", font_texto));
                addCellParagraph(parrafo, tableContent);

                addCellText("•", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Los derechos académicos que sean cursados por primera vez (no incluye el costo de cursos que deban ser repetidos por desaprobación o abandono).\n", font_texto));
                addCellParagraph(parrafo, tableContent);

                addCellText("•", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Emisión de títulos y certificados.\n", font_texto));
                addCellParagraph(parrafo, tableContent);

                addCellText("•", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Apostillado de la Haya para las versiones digital e impresa de los títulos y certificados.\n", font_texto));
                addCellParagraph(parrafo, tableContent);

                addCellText("•", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Envío postal por parte de ", font_texto));
                parrafo.Add(new Chunk("LA UNIVERSIDAD ", font_texto_bold));
                parrafo.Add(new Chunk("de los títulos y certificados hacia la sede central de ", font_texto));
                parrafo.Add(new Chunk("LA DERRAMA ", font_texto_bold));
                parrafo.Add(new Chunk("en Lima, Perú.\n", font_texto));
                addCellParagraph(parrafo, tableContent);

                addCellText("•", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Custodia para su entrega a ", font_texto));
                parrafo.Add(new Chunk("EL DOCENTE ", font_texto_bold));
                parrafo.Add(new Chunk("de los títulos y certificados remitidos por ", font_texto));
                parrafo.Add(new Chunk("LA UNIVERSIDAD ", font_texto_bold));
                parrafo.Add(new Chunk("en la sede central de ", font_texto));
                parrafo.Add(new Chunk("LA DERRAMA ", font_texto_bold));
                parrafo.Add(new Chunk("en Lima, Perú.\n\n", font_texto));
                addCellParagraph(parrafo, tableContent);

                /************************ V. OPERATIVA  ***************************/
                addCellText("V. OPERATIVA\n\n", font_texto_bold, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT, 2);
                
                addCellText("5.1", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("LA DERRAMA ", font_texto_bold));
                parrafo.Add(new Chunk("informará a ", font_texto));
                parrafo.Add(new Chunk("EL DOCENTE ", font_texto_bold));
                parrafo.Add(new Chunk("de los requisitos necesarios para el proceso de postulación y admisión al programa educativo de ", font_texto));
                parrafo.Add(new Chunk("LA UNIVERSIDAD ", font_texto_bold));
                parrafo.Add(new Chunk("y lo orientará en la recopilación de los mismos y se encargará de presentarlos a ", font_texto));
                parrafo.Add(new Chunk("LA UNIVERSIDAD", font_texto_bold));
                parrafo.Add(new Chunk(". Ese acompañamiento y orientación no suponen que ", font_texto));
                parrafo.Add(new Chunk("LA DERRAMA ", font_texto_bold));
                parrafo.Add(new Chunk("se responsabilice de la autenticidad o suficiencia de los mismos para efectos del proceso de admisión, el mismo que es de exclusiva competencia de ", font_texto));
                parrafo.Add(new Chunk("LA UNIVERSIDAD ", font_texto_bold));
                parrafo.Add(new Chunk(", por lo que ", font_texto));
                parrafo.Add(new Chunk("LA DERRAMA ", font_texto_bold));
                parrafo.Add(new Chunk("no puede garantizar a ", font_texto));
                parrafo.Add(new Chunk("EL DOCENTE ", font_texto_bold));
                parrafo.Add(new Chunk("que el mismo será admitido en el programa.\n\n", font_texto));
                addCellParagraph(parrafo, tableContent);

                //MMUCHA
                addCellText("5.2", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("EL DOCENTE ", font_texto_bold));
                parrafo.Add(new Chunk("acepta que la presentación de los requisitos para el proceso de admisión supone también la autorización para que, en caso sea admitido por ", font_texto));
                parrafo.Add(new Chunk("LA UNIVERSIDAD", font_texto_bold));
                parrafo.Add(new Chunk(", LA DERRAMA ", font_texto_bold));
                parrafo.Add(new Chunk("pueda evaluar el otorgamiento del crédito, para que por último sea LA UNIVERSIDAD quien realice el proceso de matrícula en su nombre, sin que se le requiera un nuevo consentimiento para ello. Es decir, una vez realizada la postulación, si ", font_texto));
                parrafo.Add(new Chunk("EL DOCENTE ", font_texto_bold));
                parrafo.Add(new Chunk("es admitido, y acepta el financiamiento, será matriculado en el programa.\n\n", font_texto));
                addCellParagraph(parrafo, tableContent);

                /************************ VI.	RESPONSABILIDADES  ***************************/
                addCellText("VI. RESPONSABILIDADES\n\n", font_texto_bold, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT, 2);

                addCellText("6.1", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("EL DOCENTE", font_texto_bold)); // Parte en negrita
                parrafo.Add(new Chunk(" reconoce y acepta que la elección del programa educativo ha sido realizada de manera directa y exclusiva por él. Asimismo, manifiesta conocer que ", font_texto)); // Continuación
                parrafo.Add(new Chunk("DERRAMA MAGISTERIAL", font_texto_bold)); // Parte en negrita
                parrafo.Add(new Chunk(" actúa únicamente a efectos de intermediar en el proceso de postulación. Sin embargo, la responsabilidad sobre la calidad, idoneidad y entrega de los servicios educativos recae exclusivamente en ", font_texto)); // Continuación
                parrafo.Add(new Chunk("LA UNIVERSIDAD", font_texto_bold)); // Parte en negrita
                parrafo.Add(new Chunk(".\n", font_texto)); // Parte fin
                addCellParagraph(parrafo, tableContent);

                addCellText("6.2", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("EL DOCENTE", font_texto_bold));
                parrafo.Add(new Chunk(" reconoce que ", font_texto));
                parrafo.Add(new Chunk("LA UNIVERSIDAD", font_texto_bold));
                parrafo.Add(new Chunk(" se encargará de informarle sobre el inicio del ciclo académico y cualquier modificación relevante. Asimismo, ", font_texto));
                parrafo.Add(new Chunk("EL DOCENTE", font_texto_bold));
                parrafo.Add(new Chunk(" se compromete a dirigir cualquier reclamo relacionado con el servicio educativo adquirido exclusivamente a ", font_texto));
                parrafo.Add(new Chunk("LA UNIVERSIDAD", font_texto_bold));
                parrafo.Add(new Chunk(".\n", font_texto));
                addCellParagraph(parrafo, tableContent);


                addCellText("6.3", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("EL DOCENTE", font_texto_bold));
                parrafo.Add(new Chunk(" se sujetará a los estatutos, reglamentos y toda normativa interna de ", font_texto));
                parrafo.Add(new Chunk("LA UNIVERSIDAD", font_texto_bold));
                parrafo.Add(new Chunk(" y del programa educativo.", font_texto));
                addCellParagraph(parrafo, tableContent);

                addCellText("6.4", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("EL DOCENTE", font_texto_bold));
                parrafo.Add(new Chunk(" se obliga a completar el proceso de admisión, presentando la documentación requerida de manera oportuna para garantizar una admisión exitosa. En caso de que surjan imprevistos que impidan el cumplimiento de lo indicado, ", font_texto));
                parrafo.Add(new Chunk("EL DOCENTE", font_texto_bold));
                parrafo.Add(new Chunk(" deberá informar a ", font_texto));
                parrafo.Add(new Chunk("LA DERRAMA", font_texto_bold));
                parrafo.Add(new Chunk(" de forma inmediata para completar el proceso correspondiente.\n", font_texto));
                addCellParagraph(parrafo, tableContent);

                addCellText("6.5", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Es obligación de ", font_texto));
                parrafo.Add(new Chunk("EL DOCENTE", font_texto_bold));
                parrafo.Add(new Chunk(" conocer y cumplir con los estatutos y reglamentos de ", font_texto));
                parrafo.Add(new Chunk("LA DERRAMA", font_texto_bold));
                parrafo.Add(new Chunk(" para recibir el programa educativo de manera continua y completa.\n", font_texto));
                addCellParagraph(parrafo, tableContent);

                addCellText("6.6", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Es obligación de ", font_texto));
                parrafo.Add(new Chunk("EL DOCENTE", font_texto_bold));
                parrafo.Add(new Chunk(" realizar todas las gestiones de certificación y/o titulación que amerite el programa de educación superior y el convenio ante las instancias correspondientes.\n", font_texto));
                addCellParagraph(parrafo, tableContent);

                addCellText("6.7", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("LA DERRAMA", font_texto_bold));
                parrafo.Add(new Chunk(" no asumirá responsabilidad por situaciones ajenas a su control; tales como:\n", font_texto));
                addCellParagraph(parrafo, tableContent);


                addCellText("", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph(); // Crea un nuevo párrafo cada vez
                parrafo.Add(new Chunk("(i)   Por el cumplimiento del calendario académico establecido para el programa educativo, desde la matrícula hasta la entrega de los certificados correspondientes por parte de ", font_texto));
                parrafo.Add(new Chunk("LA UNIVERSIDAD", font_texto_bold));
                parrafo.Add(new Chunk(".", font_texto));
                addCellParagraph(parrafo, tableContent);

                addCellText("", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("(ii)  Por la calidad e idoneidad de los programas educativos impartidos por ", font_texto));
                parrafo.Add(new Chunk("LA UNIVERSIDAD", font_texto_bold));
                parrafo.Add(new Chunk(".", font_texto));
                addCellParagraph(parrafo, tableContent);

                addCellText("", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("(iii) Por el incumplimiento de los reglamentos internos de ", font_texto));
                parrafo.Add(new Chunk("LA UNIVERSIDAD", font_texto_bold));
                parrafo.Add(new Chunk(" por parte de ", font_texto));
                parrafo.Add(new Chunk("EL DOCENTE", font_texto_bold));
                parrafo.Add(new Chunk(".", font_texto));
                addCellParagraph(parrafo, tableContent);

                addCellText("", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("(iv)  Por cursos que ", font_texto));
                parrafo.Add(new Chunk("EL DOCENTE", font_texto_bold));
                parrafo.Add(new Chunk(" desapruebe en el programa educativo.", font_texto));
                addCellParagraph(parrafo, tableContent);

                addCellText("", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("(v)   Por el retiro de cursos que ", font_texto));
                parrafo.Add(new Chunk("EL DOCENTE", font_texto_bold));
                parrafo.Add(new Chunk(" realice en el programa educativo.", font_texto));
                addCellParagraph(parrafo, tableContent);

                addCellText("", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("(vi)  Por el abandono del programa educativo por decisión unilateral de ", font_texto));
                parrafo.Add(new Chunk("EL DOCENTE", font_texto_bold));
                parrafo.Add(new Chunk(".", font_texto));
                addCellParagraph(parrafo, tableContent);

                addCellText("", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("(vii) Por costos adicionales al cumplimiento regular del programa educativo que imponga ", font_texto));
                parrafo.Add(new Chunk("LA UNIVERSIDAD", font_texto_bold));
                parrafo.Add(new Chunk(" que no esté en el alcance del convenio.", font_texto));
                addCellParagraph(parrafo, tableContent);

                addCellText("", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("(viii) Por la gestión y costos de validación de certificaciones y títulos en el país de residencia de ", font_texto));
                parrafo.Add(new Chunk("EL DOCENTE", font_texto_bold));
                parrafo.Add(new Chunk(", los cuales serán de su responsabilidad exclusiva, tal como la inscripción o registro en la SUNEDU.\n\n", font_texto));
                addCellParagraph(parrafo, tableContent);

                /************************ VII.	DESISTIMIENTO Y ABANDONO DEL PROGAMA EDUCATIVO  ***************************/
                addCellText("VII. DESISTIMIENTO Y ABANDONO DEL PROGAMA EDUCATIVO\n\n", font_texto_bold, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT, 2);

                addCellText("7.1", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("En el supuesto de que ", font_texto));
                parrafo.Add(new Chunk("EL DOCENTE", font_texto_bold));
                parrafo.Add(new Chunk(" decida desistirse de ser matriculado en el programa educativo, este deberá solicitar la anulación del crédito otorgado hasta tres (03) días antes de la fecha de matrícula. Vencido dicho plazo, ", font_texto));
                parrafo.Add(new Chunk("LA DERRAMA", font_texto_bold));
                parrafo.Add(new Chunk(" procederá con el descuento regular por la operación bajo la modalidad de financiamiento con fines educativos.", font_texto));
                addCellParagraph(parrafo, tableContent);

                addCellText("7.2", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("En caso de que ", font_texto));
                parrafo.Add(new Chunk("EL DOCENTE", font_texto_bold));
                parrafo.Add(new Chunk(" decida abandonar el programa educativo una vez iniciado, seguirá siendo responsable del cumplimiento de las obligaciones financieras asumidas en el contrato de crédito. Si ", font_texto));
                parrafo.Add(new Chunk("EL DOCENTE", font_texto_bold));
                parrafo.Add(new Chunk(" abandona el programa educativo, esta decisión no afectará el acuerdo inicial ni el compromiso de pago estipulado en el contrato de crédito, manteniéndose la deuda vigente.\n\n", font_texto));
                addCellParagraph(parrafo, tableContent);

                /************************ VIII.	PROTECCIÓN DE DATOS  ***************************/
                addCellText("VIII. PROTECCIÓN DE DATOS\n\n", font_texto_bold, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT, 2);

                addCellText("8.1", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("EL DOCENTE", font_texto_bold));
                parrafo.Add(new Chunk(" autoriza expresamente a ", font_texto));
                parrafo.Add(new Chunk("LA DERRAMA", font_texto_bold));
                parrafo.Add(new Chunk(" para recopilar, procesar y tratar sus datos personales con fines relacionados exclusivamente con el financiamiento del programa educativo.", font_texto));
                addCellParagraph(parrafo, tableContent);

                addCellText("8.2", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Para garantizar la ejecución del presente convenio, ", font_texto));
                parrafo.Add(new Chunk("EL DOCENTE", font_texto_bold));
                parrafo.Add(new Chunk(" consiente que sus datos personales sean transferidos a ", font_texto));
                parrafo.Add(new Chunk("LA UNIVERSIDAD", font_texto_bold));
                parrafo.Add(new Chunk(" y otras entidades asociadas necesarias para la gestión del programa educativo.", font_texto));
                addCellParagraph(parrafo, tableContent);

                addCellText("8.3", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("EL DOCENTE", font_texto_bold));
                parrafo.Add(new Chunk(" acepta y consiente la transferencia de sus datos personales fuera del territorio nacional, en caso de que ", font_texto));
                parrafo.Add(new Chunk("LA UNIVERSIDAD", font_texto_bold));
                parrafo.Add(new Chunk(" o sus procesos administrativos se encuentren ubicados en el extranjero. Esta transferencia se realizará respetando las garantías legales aplicables, de acuerdo con las normativas internacionales de protección de datos.", font_texto));
                addCellParagraph(parrafo, tableContent);

                addCellText("8.4", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("LA DERRAMA", font_texto_bold));
                parrafo.Add(new Chunk(" se compromete a implementar medidas de seguridad técnicas y organizativas adecuadas para proteger los datos personales de ", font_texto));
                parrafo.Add(new Chunk("EL DOCENTE", font_texto_bold));
                parrafo.Add(new Chunk(" contra accesos no autorizados, alteraciones, pérdidas o destrucción.\n\n", font_texto));
                addCellParagraph(parrafo, tableContent);

                /************************ IX.	DOCUMENTOS CONTRACTUALES ADICIONALES  ***************************/
                addCellText("IX. DOCUMENTOS CONTRACTUALES ADICIONALES\n\n", font_texto_bold, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT, 2);

                addCellText("9.1", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("EL DOCENTE deberá suscribir una solicitud de crédito, así como un Contrato de Crédito y sus documentos anexos (", font_texto));
                parrafo.Add(new Chunk("Adenda de crédito, los presentes Términos y Condiciones del convenio", font_texto_cursiva));
                parrafo.Add(new Chunk("), que formarán parte integral del contrato con ", font_texto));
                parrafo.Add(new Chunk("LA DERRAMA", font_texto_bold));
                parrafo.Add(new Chunk(", por el importe de las obligaciones y por el plazo que ambas partes acuerden previamente a la emisión de las órdenes de pago/desembolso.", font_texto));
                addCellParagraph(parrafo, tableContent);

                addCellText("9.2", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("En caso de no concretarse la operación de cancelación de las obligaciones dentro del plazo previsto por causa no atribuible a ", font_texto));
                parrafo.Add(new Chunk("LA DERRAMA", font_texto_bold));
                parrafo.Add(new Chunk(", el contrato quedará resuelto sin responsabilidad alguna para ", font_texto));
                parrafo.Add(new Chunk("LA DERRAMA", font_texto_bold));
                parrafo.Add(new Chunk(".\n\n", font_texto));
                addCellParagraph(parrafo, tableContent);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("\n\n\n\n\n\n\n\n", font_texto));
                addCellParagraph(parrafo, tableContent, 2);

                /************************ X.	CONSIDERACIONES ESPECÍFICAS ADICIONALES  ***************************/
                addCellText("X. CONSIDERACIONES ESPECÍFICAS ADICIONALES\n\n", font_texto_bold, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT, 2);

                addCellText("10.1", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("El presente convenio, suscrito en el marco del Convenio Específico y el Convenio Marco de Cooperación Interinstitucional entre ", font_texto));
                parrafo.Add(new Chunk("LA DERRAMA", font_texto_bold));
                parrafo.Add(new Chunk(", ", font_texto));
                parrafo.Add(new Chunk("LA UNIVERSIDAD", font_texto_bold));
                parrafo.Add(new Chunk(" y las entidades involucradas, responde al propósito de beneficiar a un grupo social específico, atendiendo a las particularidades del colectivo docente. En virtud de ello es que ha sido posible conseguir una tarifa especial que permita su accesibilidad. Sin embargo, esa tarifa es lograda considerando un pago colectivo y no individualizado. Por ello, no se contempla la devolución de pagos realizados bajo ninguna circunstancia, incluyendo deserción, retiro voluntario, abandono o desaprobación de asignaturas por parte de ", font_texto));
                parrafo.Add(new Chunk("EL DOCENTE", font_texto_bold));
                parrafo.Add(new Chunk(".", font_texto));
                addCellParagraph(parrafo, tableContent);

                addCellText("10.2", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Por las mismas razones, ", font_texto));
                parrafo.Add(new Chunk("EL DOCENTE", font_texto_bold));
                parrafo.Add(new Chunk(" acepta que, en caso no se logren las matrículas mínimas requeridas para el inicio de el programa educativo ofertado por ", font_texto));
                parrafo.Add(new Chunk("LA UNIVERSIDAD", font_texto_bold));
                parrafo.Add(new Chunk(", el presente convenio será anulado automáticamente sin que ello suponga ninguna responsabilidad por parte de ", font_texto));
                parrafo.Add(new Chunk("LA DERRAMA", font_texto_bold));
                parrafo.Add(new Chunk(" frente a ", font_texto));
                parrafo.Add(new Chunk("EL DOCENTE", font_texto_bold));
                parrafo.Add(new Chunk(".\n\n", font_texto));
                addCellParagraph(parrafo, tableContent);

                /************************ XI.	DECLARACIONES  ***************************/
                addCellText("XI. DECLARACIONES\n\n", font_texto_bold, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT, 2);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("EL DOCENTE ", font_texto_bold));
                parrafo.Add(new Chunk("declara expresamente que:\n\n", font_texto));
                addCellParagraph(parrafo, tableContent, 2);

                addCellText("a.", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("La elección del producto objeto de adquisición ha sido efectuada de manera directa y exclusiva por él.", font_texto));
                addCellParagraph(parrafo, tableContent);

                addCellText("b.", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("LA DERRAMA", font_texto_bold));
                parrafo.Add(new Chunk(" ha cumplido con proporcionarle, previamente a la suscripción del presente documento, toda la información necesaria para tomar una decisión debidamente informada.", font_texto));
                addCellParagraph(parrafo, tableContent);

                addCellText("c.", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Conoce los estatutos y reglamentos de ", font_texto));
                parrafo.Add(new Chunk("LA UNIVERSIDAD", font_texto_bold));
                parrafo.Add(new Chunk(" sobre el programa educativo del que formará parte.", font_texto));
                addCellParagraph(parrafo, tableContent);

                addCellText("d.", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("La deuda generada será regulada conforme al contrato de crédito y sus anexos, manteniéndose vigente bajo cualquier circunstancia.", font_texto));
                addCellParagraph(parrafo, tableContent);

                addCellText("e.", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Ha recibido una copia del presente documento al momento de la firma del mismo.\n\n", font_texto));
                addCellParagraph(parrafo, tableContent);

                /********************************************************************/

                addCellText("", font_texto, tableContent, Element.ALIGN_TOP, Element.ALIGN_LEFT);
                if (facial)
                {
                    addCellTable(getTableFirmaBiometrica(credito), tableContent, Element.ALIGN_CENTER, Element.ALIGN_LEFT, new CustomBorder(null, null, null, null));
                }
                else
                {
                    addCellTable(getTableFirmaManual(credito.ASODNI), tableContent, Element.ALIGN_CENTER, Element.ALIGN_LEFT, new CustomBorder(null, null, null, null));
                }
                

                document.Add(tableContent);
                document.Close();
            }
            catch(Exception ex)
            {

            }
            return outputStream;
        }

        private PdfPTable getTableFirmaManual(String dni)
        {
            float[] column_widths = { 0.5f,0.5F };
            PdfPTable table = new PdfPTable(column_widths);
            table.WidthPercentage = 50f;
            table.DefaultCell.UseAscender = true;
            table.DefaultCell.UseDescender = true;

            PdfPCell cell = new PdfPCell();
            cell.Border = PdfPCell.NO_BORDER;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.FixedHeight = 55;
            cell.CellEvent = new CustomBorder(null, null, null, solid);
            table.AddCell(cell);

            cell = new PdfPCell();
            cell.Border = PdfPCell.NO_BORDER;
            cell.CellEvent = new CustomBorder(null, null, null, null);
            table.AddCell(cell);

            cell = new PdfPCell(new Phrase("Firma del Cliente\nDNI:" + dni, font_texto));
            cell.Border = PdfPCell.NO_BORDER;
            cell.VerticalAlignment = Element.ALIGN_CENTER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.CellEvent = new CustomBorder(null, null, null, null);
            table.AddCell(cell);

            cell = new PdfPCell();
            cell.Border = PdfPCell.NO_BORDER;
            cell.CellEvent = new CustomBorder(null, null, null, null);
            table.AddCell(cell);

            return table;
        }

        private PdfPTable getTableFirmaBiometrica(CreditoEntity credito)
        {
            Font font_texto_firma = FontFactory.GetFont("Arial", 10F, Font.NORMAL);
            Font font_texto_firma_negrita = FontFactory.GetFont("Arial", 10F, Font.BOLD);

            float[] column_widths = { 0.4f, 0.12f,0.38f };
            PdfPTable table_imagen = new PdfPTable(column_widths);
            table_imagen.WidthPercentage = 50f;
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

            cell = new PdfPCell();
            cell.Border = PdfPCell.NO_BORDER;
            table_imagen.AddCell(cell);


            cell = new PdfPCell(new Phrase(credito.ASOAPENOM, font_texto_firma));
            cell.Border = PdfPCell.NO_BORDER;
            cell.CellEvent = new CustomBorder(solid, null, null, null);
            table_imagen.AddCell(cell);

            cell = new PdfPCell();
            cell.Border = PdfPCell.NO_BORDER;
            table_imagen.AddCell(cell);

            cell = new PdfPCell(new Phrase("DNI : " + credito.ASODNI, font_texto_firma));
            cell.Border = PdfPCell.NO_BORDER;
            cell.CellEvent = new CustomBorder(solid, null, null, null);
            table_imagen.AddCell(cell);

            cell = new PdfPCell();
            cell.Border = PdfPCell.NO_BORDER;
            table_imagen.AddCell(cell);

            cell = new PdfPCell(new Phrase(credito.TOKEN, font_texto_firma));
            cell.Border = PdfPCell.NO_BORDER;
            cell.CellEvent = new CustomBorder(solid, null, null, null);
            table_imagen.AddCell(cell);

            cell = new PdfPCell();
            cell.Border = PdfPCell.NO_BORDER;
            table_imagen.AddCell(cell);

            cell = new PdfPCell(new Phrase(credito.FECREG_FIRMA_BIO, font_texto_firma));
            cell.Border = PdfPCell.NO_BORDER;
            cell.CellEvent = new CustomBorder(solid, null, null, solid);
            table_imagen.AddCell(cell);

            cell = new PdfPCell();
            cell.Border = PdfPCell.NO_BORDER;
            table_imagen.AddCell(cell);

            return table_imagen;
        }
    }
}