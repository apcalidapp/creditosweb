using iTextSharp.text;
using iTextSharp.text.pdf;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class DocumentoContratoCreditoCafae
    {
        public MemoryStream crearContratoCreditoPdf(CreditoEntity credito, bool facial = false)
        {
            MemoryStream arrayOutputStream_o = new MemoryStream();
            Document document = new Document(PageSize.A4);
            try
            {
                LineDash solid = new SolidLine();
                solid.setLineaWidth(0.8f);

                document.SetMargins(20, 20, 10, 10);
                PdfWriter writer = PdfWriter.GetInstance(document, arrayOutputStream_o);
                HeaderPAPageEvent pageEvent = new HeaderPAPageEvent();
                writer.PageEvent = pageEvent;
                document.Open();

                Font font_titulo = FontFactory.GetFont("Helvetica", 12F, Font.BOLD);
                Font font_texto = FontFactory.GetFont("Helvetica", 10F, Font.NORMAL);
                Font font_texto_cursiva = FontFactory.GetFont("Helvetica", 10F, Font.ITALIC);
                Font font_texto_cursiva_9 = FontFactory.GetFont("Helvetica", 9F, Font.ITALIC);
                Font font_texto_firma = FontFactory.GetFont("Helvetica", 7F, Font.NORMAL);
                Font font_texto_firma_negrita = FontFactory.GetFont("Helvetica", 7F, Font.BOLD);

                Font font_texto_bold = FontFactory.GetFont("Helvetica", 10F, Font.BOLD);
                Font font_texto_9 = FontFactory.GetFont("Helvetica", 9F, Font.NORMAL);

                Font font_Datos = FontFactory.GetFont("Helvetica", 9F, Font.NORMAL);
                Font font_Datos_bold = FontFactory.GetFont("Helvetica", 9F, Font.BOLD);
                Font font_Datos_Dir = FontFactory.GetFont("Helvetica", 7F, Font.NORMAL);


                float[] columnWidths = { 1 };
                PdfPTable table1 = new PdfPTable(columnWidths);
                table1.WidthPercentage = 100f;
                table1.DefaultCell.UseAscender = true;
                table1.DefaultCell.UseDescender = true;
                table1.DefaultCell.Padding = 4;

                string texto = "";

                string sEspacio = "                                                ";
                string sDocente = credito.ASOAPENOM;
                string sDNI = credito.ASODNI;
                string sCredito = credito.CREDID;
                string sFechaCre = credito.CREFOTORG.ToString();
                string sDia = sFechaCre.Substring(0, 2);
                int nMes = Int32.Parse(sFechaCre.Substring(3, 2));
                string[] meses = new string[] { "Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto", "Setiembre", "Octubre", "Noviembre", "Diciembre" };
                string sMesDes = meses[nMes - 1];
                string sAnio = sFechaCre.Substring(6, 4);

                string sFechaTexto = "  " + sDia + " día(s) del mes de " + sMesDes + " del " + sAnio + ".";

                string direccion = "";
                if (credito.ASODIR != null)
                {
                    if (credito.ASODIR.Length > 80)
                        direccion = credito.ASODIR.Substring(0, 80);
                    else
                        direccion = credito.ASODIR;
                }
                              

                Paragraph parrafo = new Paragraph(sEspacio, font_titulo);
                parrafo.SetLeading(0, 0);
                parrafo.Add(new Chunk("TITULAR: ", font_Datos));
                parrafo.Add(new Chunk(sDocente, font_Datos_bold));
                document.Add(parrafo);

                parrafo = new Paragraph(sEspacio, font_titulo);
                parrafo.Add(new Chunk("DNI: ", font_Datos));
                parrafo.Add(new Chunk(sDNI, font_Datos_bold));
                parrafo.Add(new Chunk("            ", font_Datos));
                parrafo.Add(new Chunk("CONTRATO: ", font_Datos));
                parrafo.Add(new Chunk(sCredito, font_Datos_bold));
                parrafo.Add(new Chunk("            ", font_Datos));
                parrafo.Add(new Chunk("FECHA: ", font_Datos));
                parrafo.Add(new Chunk(sFechaCre, font_Datos_bold));
                parrafo.SpacingBefore = -5;
                document.Add(parrafo);

                parrafo = new Paragraph(sEspacio, font_titulo);
                parrafo.Add(new Chunk("DIRECCIÓN: ", font_Datos_Dir));
                parrafo.Add(new Chunk(direccion, font_Datos_Dir));
                parrafo.SpacingBefore = -5;
                document.Add(parrafo);

                parrafo = new Paragraph("CONTRATO DEL CRÉDITO", font_titulo);
                parrafo.Alignment = Element.ALIGN_CENTER;
                parrafo.SpacingAfter = 10;
                parrafo.SpacingBefore = 2;
                document.Add(parrafo);

                //1
                texto = "Conste por el presente documento privado el Contrato de Crédito que celebran de una parte la DERRAMA MAGISTERIAL, con RUC 20136424867, con domicilio en la Av. Gregorio Escobedo 598, Jesús María, Lima, debidamente representada por su Presidente de Directorio, Profesora ";
                parrafo = new Paragraph(texto, font_texto);
                parrafo.Add(new Chunk(credito.PD_NOMBRE, font_texto_bold));

                parrafo.Add(new Chunk(", identificado con DNI N°", font_texto));
                parrafo.Add(new Chunk(credito.PD_DNI, font_texto_bold));

                texto = " y por su Gerente General, Profesor ";
                parrafo.Add(new Chunk(texto, font_texto));
                parrafo.Add(new Chunk(credito.GG_NOMBRE, font_texto_bold));

                parrafo.Add(new Chunk(", identificado con DNI N°", font_texto));
                parrafo.Add(new Chunk(credito.GG_DNI, font_texto));

                texto = ", ambos con poderes inscritos en la Partida Electrónica Nº 12043559 del Registro de Personas Jurídicas de la Oficina Registral de Lima, a la que en adelante se le denominará DERRAMA; y de la otra parte, el docente solicitante, cuya identificación, domicilio y demás datos se consignan en este documento, a quien en adelante se le denominará EL DOCENTE, en los términos y condiciones de las cláusulas siguientes:\n"
                    + "PRIMERA: LAS PARTES. EL DOCENTE es una persona natural, que de acuerdo a lo establecido en el D.S. 078-65- ED, así como en los Estatutos de DERRAMA aprobados mediante DS 021-88-ED y su modificatoria según RM 371- 2001-ED, reúne las condiciones de docente y, por lo tanto, es sujeto de crédito de acuerdo con las normas, políticas y procedimientos crediticios de DERRAMA. DERRAMA es una institución de previsión social creada por las normas antes referidas, que presta, entre otros, el servicio de otorgamiento de créditos a docentes que prestan servicios en los distintos niveles y modalidades del sector educación, con excepción del nivel universitario.\n"
                    + "SEGUNDA: OBJETO. Por el presente contrato, DERRAMA declara haber aprobado la solicitud de crédito presentada por EL DOCENTE, y, por lo tanto, conviene en otorgarle un crédito cuya moneda, importe, cronograma de pagos, plazo, tasa de interés compensatorio efectivo anual y tasa de interés moratorio nominal anual se detallan en la Hoja Resumen que se entrega a EL DOCENTE a la firma del presente Contrato y que forma parte integrante del mismo. En tal virtud, EL DOCENTE declara haber leído y conocer el contenido de la Hoja Resumen al momento de la suscripción del presente contrato, encontrándose conforme con los términos y condiciones de la misma. EL DOCENTE declara que la información proporcionada y los documentos presentados en su solicitud son exactos y veraces y tienen carácter de Declaración Jurada. Por su parte, EL DOCENTE se obliga a devolver el capital prestado, así como los intereses pactados y demás conceptos aplicables según la Hoja Resumen, en las cantidades y en los plazos establecidos en el cronograma de pagos.\n"
                      + "TERCERA: EMISIÓN, MODALIDAD Y VIGENCIA DE LAS ÓRDENES DE DESEMBOLSO. DERRAMA se obliga a desembolsar el monto del crédito bajo una de las siguientes modalidades: (i) orden de desembolso bancaria y ii) transferencia bancaria o depósito en cuenta. La vigencia de dichas órdenes se sujetará a los siguientes plazos:\n"
                      + "3.1 Tratándose de orden de desembolso bancaria, EL DOCENTE deberá acudir al banco designado para su cobro respectivo dentro de las 72 horas desde la aprobación del crédito, liberando a DERRAMA de cualquier responsabilidad que la demora en el cobro por causa imputable a EL DOCENTE pueda ocasionar.\n"
                      + "3.2 Tratándose de transferencia bancaria o depósito en";
               
                parrafo.Add(new Chunk(texto, font_texto));

                PdfPCell cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.SetLeading(12, 0);

                table1.AddCell(cell);


                PdfPTable table2 = new PdfPTable(columnWidths);
                table2.WidthPercentage = 100f;
                table2.DefaultCell.UseAscender = true;
                table2.DefaultCell.UseDescender = true;


                texto = "cuenta, DERRAMA autorizará la transferencia bancaria o el depósito en cuenta al lugar o a la cuenta que EL DOCENTE indique, dentro del plazo máximo de 24 horas desde la aprobación del crédito, sujeto a los procedimientos propios de cada entidad bancaria. La constancia de transferencia bancaria o depósito en cuenta que obtenga DERRAMA será documento suficiente para acreditar el desembolso.\n"
                      + "DERRAMA se reserva el derecho de suspender el desembolso del crédito si se produce una variación adversa en las condiciones del mercado financiero o de capitales y/o en las condiciones políticas, económicas y/o de riesgo operativo y/o legales locales y/o la situación financiera de "
                      + "EL DOCENTE y/o en general las circunstancias en las que fue aprobado el otorgamiento del crédito. Para el ejercicio de este derecho, bastará que DERRAMA remita a EL DOCENTE una comunicación escrita dejando constancia de la decisión sobre el no desembolso del crédito. El ejercicio de este derecho no generará responsabilidad a DERRAMA en tanto las causales de la suspensión sean atribuibles a EL DOCENTE, o se deban a eventos de caso fortuito, fuerza mayor o variaciones adversas que modifiquen sustancialmente las condiciones en que el crédito fue aprobado.\n"
                      + "CUARTA: COBRO AUTOMÁTICO VÍA DESCUENTO DE PLANILLAS O VÍA CARGO EN CUENTA. EL DOCENTE, con su sola firma puesta en el presente contrato y sin necesidad de otro documento adicional, autoriza voluntariamente y en forma expresa e irrevocable a DERRAMA, a efectuar la cobranza mensual de las cuotas del crédito, incluidos los meses de Julio y Diciembre, mediante descuentos automáticos a través de la Planilla Única de Remuneraciones administrada por el Ministerio de Educación, Dirección Regional de Educación, Dirección Sub Regional de Educación, Unidad de Gestión Educativa Local, Entidades Educativas Autónomas y Otros, en armonía con lo establecido en la Ley General del Sistema Nacional de Presupuesto y sus normas complementarias o conexas; autorización que mantendrá vigente hasta que quede cancelada la totalidad del saldo adeudado. Igualmente, EL DOCENTE autoriza a DERRAMA a efectuar la cobranza de las cuotas del crédito con cargo a las cuentas de ahorro abiertas para el abono de sus remuneraciones en las instituciones bancarias y, de ser el caso, a efectuar la cobranza a través de otras entidades públicas o privadas, para lo cual, DERRAMA podrá celebrar los convenios o contratos que estime convenientes.\n"
                      + "QUINTA: INTERESES. El crédito otorgado generará intereses compensatorios desde la fecha de desembolso, de acuerdo a la Tasa Efectiva Anual (TEA), bajo el sistema de amortización de cuotas fijas. Las partes acuerdan expresamente que la tasa de interés compensatorio estará sujeta a variación y podrán ser modificados por DERRAMA, ya sea a través de un incremento o una reducción de tales conceptos. Queda establecido que cualquier modificación a la que se hace referencia anteriormente será puesta en conocimiento de EL DOCENTE mediante notificaciones, esquelas, correo electrónico y/u otros medios que prueben fehacientemente su recepción. "
                      + "De no estar conforme con las modificaciones establecidas por DERRAMA, respecto de las tasas de interés u otras condiciones del Contrato,";
                      
                cell = new PdfPCell(new Phrase(texto, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.SetLeading(12, 0);

                table2.AddCell(cell);
                              

                float[] columnWidthsx = { 3, 0.1f, 3 };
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

                //2
                document.NewPage();

                table1 = new PdfPTable(columnWidths);
                table1.WidthPercentage = 100f;
                table1.DefaultCell.UseAscender = true;
                table1.DefaultCell.UseDescender = true;



                texto =
                     "EL DOCENTE podrá solicitar la resolución del Contrato comunicando su decisión por escrito a DERRAMA. En tal caso, EL DOCENTE deberá cancelar previamente el saldo pendiente de su Crédito.\n"
                    + "SEXTA: DERECHO Y PROCEDIMIENTO DE ENDOSO DE UN SEGURO DE VIDA – DESGRAVAMEN. Dejo constancia de haber sido informado, previamente a la contratación, acerca de mi derecho y el procedimiento para endosar un seguro de vida – Desgravamen. Para ello deberé tener en cuenta las características de la póliza a endosar, que deberá ser emitida por una aseguradora debidamente registrada y autorizada por la "
                    + "Superintendencia de Banca, Seguros y AFP (SBS).\n"
                    + "SÉPTIMA: INFORMACIÓN CONTENIDA EN LA HOJA RESUMEN. EL DOCENTE declara expresamente conocer la información contenida en la Hoja Resumen mencionada en la Cláusula Segunda del presente Contrato.\n"
                    + "OCTAVA: REPRESENTACIÓN DEL CRÉDITO EN TÍTULO VALOR. El presente crédito está representado por un PAGARÉ incompleto, suscrito por EL DOCENTE a la orden de DERRAMA. En caso de incumplimiento de las obligaciones asumidas por EL DOCENTE, DERRAMA procederá a completar dicho título valor y ponerlo a cobro por si, o quien se encuentre en legítima tenencia del mismo. La emisión del PAGARÉ se rige por lo siguiente: (i) El número del pagaré será el mismo que el del contrato de crédito; (ii) la fecha de emisión del PAGARÉ será la fecha de suscripción del presente contrato; (iii) la fecha de vencimiento del PAGARÉ será la fecha que DERRAMA considere adecuada para el efectivo ejercicio de las acciones cambiarias requeridas sobre el total adeudado; (iv) la tasa de interés compensatorio será la que corresponda a la estructura de créditos vigente (Tarifario de Crédito) al momento en que sea completado dicho título; (v) el PAGARÉ será emitido con la cláusula \"sin protesto\"; (vi) el importe será el saldo deudor a cargo de EL DOCENTE, correspondiente a la fecha en que se complete el título valor, el cual incluirá los intereses compensatorios pactados, así como los gastos de cobranzas y todos los demás conceptos que resulten aplicables, de conformidad con lo establecido por el Artículo 10º de la Ley de Títulos Valores, y (vii) DERRAMA podrá transferir el pagaré a terceros, sea en propiedad o en procuración. EL DOCENTE declara expresamente haber recibido de DERRAMA una copia del PAGARÉ incompleto mencionado en el párrafo anterior, renunciando expresamente a la inclusión en el mismo de cualquier cláusula que prohíba o limite su libre transferencia o endoso.\n"
                    + "Las partes dejan expresa constancia que de conformidad con el Artículo 1279º del Código Civil, la emisión, renovación, modificación del plazo o del lugar del pago o cualquier otro cambio accesorio de la obligación, no producirán novación.\n"
                    + "Las partes, haciendo uso de la facultad que les confiere el Artículo 1233º del Código Civil, convienen expresamente en que la emisión y entrega del PAGARÉ o de cualquier otro título valor que constituya orden o promesa de pago, en "
                    + "ningún caso extinguirá la obligación primitiva, aún en caso éstos hubieran sido perjudicados por cualquier causa, inclusive por culpa del acreedor. Solo se extinguirá la obligación primitiva cuando haya sido íntegramente cancelada la obligación.\n"
                    + "NOVENA: CUOTAS EN PROCESO DE COBRANZA. Durante la ejecución del contrato podrán generarse cuotas";
                
                parrafo = new Paragraph(texto, font_texto);
                

                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.SetLeading(12, 0);
                table1.AddCell(cell);


                table2 = new PdfPTable(columnWidths);
                table2.WidthPercentage = 100f;
                table2.DefaultCell.UseAscender = true;
                table2.DefaultCell.UseDescender = true;

                texto =
                     "en proceso de cobranza, entendidas como aquellas que, habiendo sido enviadas a cobro por DERRAMA a las entidades señaladas en la cláusula Cuarta para ser descontadas a través de la planilla única de remuneraciones de EL DOCENTE, se mantengan pendientes de ser abonadas a DERRAMA por éstas a la fecha de cierre mensual del cronograma de pagos del crédito. Dichas cuotas serán acreditadas como pagadas en la fecha en que se realice el abono por parte de dichas entidades a DERRAMA. De existir cuotas en proceso de cobranza en caso EL DOCENTE realice pagos parciales o totales del crédito, DERRAMA, previa verificación de que no existe "
                    + "deuda vigente, procederá a su devolución.\n"
                    + "DÉCIMA: OBLIGACIÓN DE PAGO DEL CRÉDITO. EL DOCENTE pagará el importe del crédito otorgado más los intereses compensatorios, cuyos montos están detallados en la Hoja Resumen. Los pagos que realice EL DOCENTE se aplicarán en el orden siguiente: i) Interés compensatorio, y ii) Capital. En caso no se efectúen oportunamente los descuentos automáticos señalados en la cláusula Cuarta, las cuotas fijas mensuales establecidas en el cronograma de pagos deberán ser pagadas por EL DOCENTE en efectivo en cualquiera de las ventanillas de pago de DERRAMA en Lima (Sede Central y Agencias), o en provincias (Oficinas Desconcentradas). En su defecto, EL DOCENTE se obliga a abonar los referidos importes en las cuentas recaudadoras, otras cuentas bancarias autorizadas u otros medios autorizados por DERRAMA. En caso contrario, el DOCENTE incurrirá en mora automática desde el día siguiente al de la respectiva fecha de vencimiento de dicha(s) cuota(s) sin necesidad de requerimiento, quedando facultada DERRAMA al cobro de intereses moratorios.\n"
                    + "DÉCIMO PRIMERA: PAGO ANTICIPADO/ADELANTO DE CUOTAS. Los pagos anticipados podrán ser realizados por EL DOCENTE en cualquier oportunidad y cuantas veces lo estime conveniente, debiendo ser por montos superiores a dos cuotas del Crédito, incluyendo aquella exigible en el período. En caso de que el pago sea por un monto menor o igual a dos cuotas, éste se considerará como adelanto de cuotas.\n"
                    + "En los pagos anticipados, ya sea por la totalidad del crédito o por algunas de las cuotas, se considerarán los intereses compensatorios a la fecha de pago y el capital. Tratándose de pagos anticipados de algunas de las cuotas establecidas en el cronograma de pagos, primero se cancelarán las cuotas por vencer, a partir de la última, en forma ascendente, aplicándose los importes pagados, en primer orden, a los intereses compensatorios, y finalmente al capital. Si existiesen cuotas vencidas, éstas tendrán prioridad en su pago, de acuerdo con la antigüedad de la fecha de vencimiento. Para dicho efecto, EL DOCENTE deberá comunicar por escrito su voluntad para realizar el "
                    + "pago y ceñirse al procedimiento establecido para efectuar la cancelación anticipada, sin pago de penalidad alguna. DERRAMA, en defecto de comunicación por parte de EL DOCENTE, aplicará cualquier pago anticipado recibido de éste, reduciendo el número de cuotas.\n"
                    + "DÉCIMO SEGUNDA: INCUMPLIMIENTO DE PAGO. En caso de incumplimiento en el pago de una o más cuotas del Crédito de acuerdo con el cronograma de pagos establecido en la Hoja Resumen, EL DOCENTE autoriza expresamente a DERRAMA a hacerse cobro de ésta(s), aplicándola(s) al monto acumulado de sus aportes, en el orden de imputación establecido en la Cláusula Decima. Alternativamente y a";
                parrafo = new Paragraph(texto, font_texto);

          
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.SetLeading(12, 0);
                table2.AddCell(cell);


                table = new PdfPTable(columnWidthsx);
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

                //3
                document.NewPage();

                table1 = new PdfPTable(columnWidths);
                table1.WidthPercentage = 100f;
                table1.DefaultCell.UseAscender = true;
                table1.DefaultCell.UseDescender = true;

                table2 = new PdfPTable(columnWidths);
                table2.WidthPercentage = 100f;
                table2.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;


                texto =
                     "sólo criterio de DERRAMA, ésta podrá dar por vencidos todos los plazos y procederá al cobro del íntegro de lo adeudado, pudiendo para tal efecto iniciar las acciones administrativas y judiciales necesarias para el cobro del íntegro de la deuda, sus intereses, costos, gastos y otros. En caso DERRAMA no realice el descuento en la Planilla de EL DOCENTE en la fecha o período correspondiente (cuota/mes), este último autoriza de manera expresa a DERRAMA a descontar en forma adicional a la cuota del periodo en proceso, un importe mayor, con la finalidad de amortizar el saldo vencido, y sin exceder el límite permitido por las normas aplicables.\n"
                    + "DÉCIMO TERCERA: VERACIDAD DE LA INFORMACION EL DOCENTE declara que la documentación, información, o datos proporcionados por él a DERRAMA para la evaluación, sustentación y/ o aprobación del crédito otorgado es verdadera y fidedigna. DERRAMA podrá resolver el contrato y dar por vencidos todos los plazos, procediendo al cobro del íntegro de lo adeudado si comprueba que dicha información o documentación o dato proporcionados por EL DOCENTE para sustentar u obtener el crédito otorgado en virtud de este Contrato o cualquier otro crédito u operación realizada ante DERRAMA, fueran falsos o, tratándose de documentos, éstos hubieran sido adulterados o alterados.\n"
                    + "DÉCIMO CUARTA: REFINANCIACIÓN DEL CRÉDITO. Las solicitudes de refinanciación del crédito, presentadas por EL DOCENTE a DERRAMA, serán evaluadas teniendo en cuenta, entre otros parámetros, la capacidad de pago de EL DOCENTE. En caso DERRAMA apruebe la solicitud de refinanciación, EL DOCENTE deberá suscribir los documentos contractuales que contengan las nuevas condiciones aplicables al crédito refinanciado.\n"
                    + "El otorgamiento del presente crédito y sus eventuales refinanciaciones se efectúan en el marco del Convenio Interinstitucional vigente entre LA DERRAMA y el Comité de Administración del Fondo de Asistencia y Estímulo (CAFAE). En caso de terminación del referido Convenio entre LA DERRAMA y CAFAE, por cualquier causa, CAFAE asume la obligación de cancelar la totalidad de la cartera vigente vinculada a dicho convenio, incluyendo los créditos refinanciados, conforme a los términos y condiciones establecidos en el propio Convenio.\n"
                    + "DÉCIMO QUINTA: INCOBRABILIDAD DEL CRÉDITO. En caso de cese voluntario o involuntario por invalidez, fallecimiento, renuncia o separación definitiva del "
                    + "Magisterio, EL DOCENTE autoriza a DERRAMA para que, en el momento de efectuarse la liquidación de Beneficios Previsionales respectiva, y salvo el supuesto de aplicación del Seguro de Vida - Desgravamen previsto en la cláusula Sexta, ésta aplique a la deducción parcial o total del saldo pendiente del crédito vigente. Si esta liquidación resultase insuficiente, las cuotas pendientes de pago serán canceladas de acuerdo con lo establecido en las Cláusulas Cuarta y Décima de este Contrato, sin perjuicio de aplicar a solo criterio de DERRAMA lo establecido en la Cláusula Octava para su cobro, o mediante otras modalidades que establezca DERRAMA.\n"
                    + "DÉCIMO SEXTA: DESISTIMIENTO DEL CRÉDITO. En caso de desistimiento del crédito, EL DOCENTE deberá comunicar por escrito su decisión a DERRAMA antes que se haya emitido la orden de desembolso bancaria, la transferencia bancaria o el depósito en cuenta respectivos, de ser el caso. Una vez concretado el desembolso,";
                                 
                
                parrafo = new Paragraph(texto, font_texto);

                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.SetLeading(12, 0);
                table1.AddCell(cell);


                table2 = new PdfPTable(columnWidths);
                table2.WidthPercentage = 100f;
                table2.DefaultCell.UseAscender = true;
                table2.DefaultCell.UseDescender = true;

                texto =
                    "cualquier devolución que realice EL DOCENTE a DERRAMA, sea de manera total o parcial, se considerará como pago anticipado, siguiendo el procedimiento indicado en la Cláusula Décimo Primera del presente contrato.\n"
                    + "DÉCIMO SÉPTIMA: NULIDAD. En caso de que una o más de las estipulaciones pactadas en el presente contrato devengan en nulas por haberlo declarado así la Ley aplicable, dicha nulidad se restringirá únicamente a dichas "
                    + "cláusulas, y siempre que sean separables del contrato, manteniéndose vigentes las demás.\n"
                    + "DÉCIMO OCTAVA: DEVOLUCIÓN DE DINERO. En caso DERRAMA deba efectuar una devolución de dinero a EL DOCENTE, ésta podrá realizarse a través de depósito en cuenta bancaria del Banco de la Nación o, de ser el caso, en aquella en la cual reciba sus haberes.\n"
                    + "DÉCIMO NOVENA: PUBLICIDAD DE INFORMACIÓN. LA DERRAMA mantiene a disposición de EL DOCENTE la información para su consulta a través de su Portal Institucional (www.derrama.org.pe), precisándose de forma cierta y correcta los términos referidos a los aspectos siguientes: "
                    + " a) Las tasas de interés; y b) el cálculo de intereses.\n"
                    + "VIGÉSIMA: ACEPTACIÓN DEL CONTRATO POR PARTE DEL DOCENTE. EL DOCENTE declara su aceptación a los términos y condiciones del presente contrato y de todos los demás documentos relacionados, a través de i) su firma manuscrita; ii) su firma biométrica facial, u iii) otros medios electrónicos o magnéticos. En caso que EL DOCENTE adolezca de algún impedimento físico que no le permita aceptar el crédito mediante su firma, podrá sustituirla por la impresión de su huella dactilar, la cual tendrá los mismos efectos y validez para todos los fines de ley.\n"
                    + "VIGÉSIMO PRIMERA: CONTRATACIÓN POR MEDIOS ELECTRÓNICOS Y/O MAGNÉTICOS: DERRAMA y EL DOCENTE reconocen de mutuo acuerdo, que el presente contrato puede ser suscrito a través de medios electrónicos y/o magnéticos, para lo cual, también a través de estos mismos medios, el DOCENTE deberá autorizar la afectación de su planilla de haberes para el pago de las cuotas del crédito. En adición a ello y ante el eventual "
                    + "posterior requerimiento de DERRAMA, EL DOCENTE de obliga a firmar -y poner su huella dactilar- en los documentos internos que autorizan los descuentos por convenio, en su versión impresa. Ante la negación de la firma de dichos documentos, DERRAMA queda autorizada a exigir el cobro del monto total adeudado a utilizar el respectivo pagaré según lo establecido en la cláusula octava. DERRAMA queda obligada, ante el requerimiento de EL DOCENTE, a ofrecer copia del contrato en el mismo medio en que este haya sido pactado. Los medios a través de los cuales puede acceder EL DOCENTE para informarse sobre el saldo, estado de cuenta o detalles del cobro de crédito, serán los que DERRAMA ponga a su disposición.\n"
                    + "VIGÉSIMO SEGUNDA: INFORMACIÓN A CENTRALES DE RIESGO Y SBS. DERRAMA se reserva el derecho de informar a las Centrales de Riesgo de Crédito públicas y/o privadas, respecto de las deudas y/o estado de los créditos otorgados a EL DOCENTE, según las normas de la Superintendencia de Banca, Seguros y AFP, así como la Ley de Protección de Datos Personales.\n"
                    + "VIGÉSIMO TERCERA: GARANTE SOLIDARIO. Firman este Contrato, la(s) persona(s) natural(es) y/o jurídica(s) que se constituyen como fiador(es) Solidario(s), en consecuencia, asumirá(n) la obligación de pagar a";
                    

                parrafo = new Paragraph(texto, font_texto);


                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.SetLeading(12, 0);
                table2.AddCell(cell);


                table = new PdfPTable(columnWidthsx);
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

                // 4
                document.NewPage();
                
                table1 = new PdfPTable(columnWidths);
                table1.WidthPercentage = 100f;
                table1.DefaultCell.UseAscender = true;
                table1.DefaultCell.UseDescender = true;

                table2 = new PdfPTable(columnWidths);
                table2.WidthPercentage = 100f;
                table2.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;

                texto =
                     "DERRAMA todas las sumas que EL DOCENTE deba o pueda deber al Banco por el Préstamo y por este Contrato.\n"
                    + "El(los) fiador(es) acepta(n) desde ya las prórrogas (ampliación del plazo del vencimiento del Préstamo) y renovaciones que DERRAMA pueda concederle a EL DOCENTE, sin necesidad que esas prorrogas o renovaciones les sean comunicadas.\n"
                    + "El(los) fiador(es) renuncia(n) a la facultad de pedir a "
                    + "DERRAMA que, antes de proceder al cobro de la deuda contra él(ellos), realice la gestión de cobro con EL DOCENTE (renuncia al Beneficio de Excusión). Asimismo, el(los) fiador(res) renuncia(n) a pedir DERRAMA que haga efectivo su derecho iniciando una demanda contra EL DOCENTE (renuncia a la facultad otorgada por el Artículo 1899 del Código Civil).\n"
                    + "Las garantías constituidas a favor de DERRAMA benefician a DERRAMA y no al(los) fiador(es).\n"
                    + "Las eventuales dudas, disputas o controversias entre DERRAMA y el(los) fiador(es) se resolverán de la misma forma en que deben resolverse las disputas entre DERRAMA y EL DOCENTE (Cláusula vigésimo quinta).\n"
                    + "La firma de el(los) fiador(es), constituye la presente Fianza Solidaria conforme a las condiciones indicadas en esta cláusula, siendo aplicable las demás disposiciones legales vigentes.\n"
                    + "VIGÉSIMO CUARTA: COMPROMISO ANTICORRUPCIÓN. Las partes se comprometen y obligan a no ofrecer u obtener ningún beneficio inapropiado o acto de corrupción o soborno en relación a la negociación, conclusión o cumplimiento de este contrato, que constituya violación a las leyes anti soborno y anticorrupción aplicables.\n"
                    + "VIGÉSIMO QUINTA: PROTECCIÓN DE DATOS PERSONALES. En cumplimiento de la Ley N° 29733, Ley de Protección de Datos Personales, su Reglamento aprobado por el Decreto Supremo N° 0016-2024-JUS y demás normativa aplicable, las partes declaran que el tratamiento de los datos personales de EL DOCENTE en el marco del presente contrato será realizado por la Derrama Magisterial (DM), identificada con R.U.C. N° 20136424867, con domicilio en Av. Gregorio Escobedo 598, Distrito de Jesús María, provincia y departamento de Lima. "
                    + "LA DERRAMA administra un banco de datos personales denominado \"DOCENTES DM CREDITOS\", registrado ante la Autoridad Nacional de Protección de Datos Personales con el Código RNPDP 09924, en el cual se almacena la información proporcionada por EL DOCENTE con la finalidad de evaluar, otorgar y administrar los productos financieros contratados, realizar gestiones de cobranza y recuperación de deuda, remitir comunicaciones sobre el estado del crédito y cumplir con las disposiciones legales en materia financiera y tributaria. "
                    + "Los datos personales tratados incluyen información identificativa, de contacto y financiera, tales como nombres y apellidos, documento de identidad, dirección, correo electrónico, número telefónico, ingresos,";
                                      
                parrafo = new Paragraph(texto, font_texto);

                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.SetLeading(12, 0);
                table1.AddCell(cell);


                table2 = new PdfPTable(columnWidths);
                table2.WidthPercentage = 100f;
                table2.DefaultCell.UseAscender = true;
                table2.DefaultCell.UseDescender = true;

                texto =
                     "historial crediticio y cualquier otro dato relevante para la evaluación del crédito y su posterior gestión. Dichos datos son indispensables para la ejecución del contrato y cumplimiento de obligaciones legales. Los datos personales serán conservados durante el tiempo necesario para la ejecución de la relación contractual y, posteriormente, por el período requerido por las normas contables, tributarias y de prevención de lavado de activos. Una vez vencido dicho plazo, serán eliminados, salvo que una normativa específica exija su conservación.\n"
                    + "LA DERRAMA no transferirá, cederá ni divulgará los datos personales de EL DOCENTE a terceros, ya sean nacionales o internacionales. Sin embargo, podrá compartirlos con entidades públicas o privadas únicamente cuando exista un requerimiento legal, judicial o administrativo, emitido en el ejercicio de las potestades legales de la autoridad competente. EL DOCENTE tiene derecho a solicitar el acceso, actualización, "
                    + "rectificación, inclusión, supresión, oposición al tratamiento de sus datos personales y revocación de su consentimiento. "
                    + "Para ejercer estos derechos, deberá enviar una solicitud escrita al correo protecciondatos@derrama.org.pe, indicando su nombre, apellidos, domicilio de notificación, copia de su DNI o Pasaporte y la petición concreta. En caso de no recibir respuesta, podrá presentar una reclamación ante la Autoridad Nacional de Protección de Datos Personales. LA DERRAMA garantiza la seguridad, confidencialidad e integridad de los datos personales conforme a la normativa vigente y se compromete a adoptar medidas técnicas y organizativas adecuadas para prevenir accesos no autorizados, pérdidas o alteraciones.\n"
                    + "VIGÉSIMO SEXTA: DOMICILIO Y JURISDICCIÓN. Para todos los efectos de este Contrato, las partes señalan como su domicilio los indicados en la introducción del presente documento, lugares en los que se tendrán por bien efectuadas todas las notificaciones entre las partes derivadas de la interpretación y/o ejecución del presente Contrato. Las partes renuncian al fuero de sus domicilios y "
                    + "se someten a la competencia de los jueces y tribunales del Distrito Judicial de Lima Centro.\n"
                    + "El presente Contrato y los documentos que en él se mencionan constituyen la expresión de la voluntad de las partes, declarando EL DOCENTE haber tomado pleno y completo conocimiento de su contenido previamente a su suscripción. Sin perjuicio de la documentación y operatividad que aplican sobre el desembolso pactado, EL DOCENTE declara conocer que el presente contrato es uno de mutuo dinerario, regido en todo lo no establecido en él por el Título V del Código Civil.\n"
                    + "En fe de lo cual y para su fiel cumplimiento, las partes suscriben el presente Contrato en señal de conformidad a los " + sFechaTexto;

                cell = new PdfPCell(new Phrase(texto, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.SetLeading(12, 0);
                table2.AddCell(cell);


                table = new PdfPTable(columnWidthsx);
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
                // fin 4


                //facial = true;
                //credito.FOTO = Convert.FromBase64String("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");


                if (!facial)
                {

                    float[] columnWidthsF = { 3.8f, 0.4f, 4, 0.4f, 3.6f, 0.4f, 4 };
                    table = new PdfPTable(columnWidthsF);
                    table.WidthPercentage = 100f;
                    table.DefaultCell.UseAscender = true;
                    table.DefaultCell.UseDescender = true;
                    table.SpacingBefore = 20;

                    // IMAGEN
                    Image imageX = null;
                    if (credito.FIRMA_DIG_PD != null)
                    {
                        imageX = Image.GetInstance(credito.FIRMA_DIG_PD);
                        imageX.ScaleToFit(250, 60);                       
                        cell = new PdfPCell(imageX);
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.VerticalAlignment = Element.ALIGN_CENTER;
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                        cell.Padding = 1;
                    }
                    else
                    {
                        cell = new PdfPCell();
                    }

                    table.AddCell(cell);

                    cell = new PdfPCell();
                    cell.Border = PdfPCell.NO_BORDER;
                    table.AddCell(cell);

                    Image imageX2 = null;
                    if (credito.FIRMA_DIG_GG != null)
                    {
                        imageX2 = Image.GetInstance(credito.FIRMA_DIG_GG);
                        imageX2.ScaleToFit(140, 60);
                        cell = new PdfPCell(imageX2);
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.VerticalAlignment = Element.ALIGN_CENTER;
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                        cell.Padding = 1;
                    }
                    else
                    {
                        cell = new PdfPCell();
                    }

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

                    cell = new PdfPCell();
                    cell.Border = PdfPCell.NO_BORDER;
                    table.AddCell(cell);


                    cell = new PdfPCell(new Phrase("PRESIDENTE DEL DIRECTORIO\nDNI: " + credito.PD_DNI, font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.CellEvent = new CustomBorder(null, null, solid, null);
                    table.AddCell(cell);

                    cell = new PdfPCell();
                    cell.Border = PdfPCell.NO_BORDER;
                    table.AddCell(cell);

                    cell = new PdfPCell(new Phrase("GERENTE GENERAL\nDNI: " + credito.GG_DNI, font_texto));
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

                    //cell = new PdfPCell(new Phrase("FIRMA DEL DOCENTE TITULAR\nDNI:" + credito.ASODNI, font_texto));
                    cell = new PdfPCell(new Phrase("FIRMA DEL DOCENTE TITULAR\nDNI: " + sDNI, font_texto));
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
                    image.ScaleToFit(48, 200);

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


                    float[] columnWidthsF = { 3.2f, 0.2f, 3.4f, 0.2f, 3.2f, 0.2f, 6f };
                    table = new PdfPTable(columnWidthsF);
                    table.WidthPercentage = 100f;
                    table.DefaultCell.UseAscender = true;
                    table.DefaultCell.UseDescender = true;
                    table.SpacingBefore = 20;

                    //
                    // IMAGEN
                    //Image image = Image.GetInstance(credito.FIRMA_DIG_GG);
                    Image imageX = null;
                    if (credito.FIRMA_DIG_PD != null)
                    {
                        imageX = Image.GetInstance(credito.FIRMA_DIG_PD);
                        imageX.ScaleToFit(250, 60);
                        cell = new PdfPCell(imageX);
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.VerticalAlignment = Element.ALIGN_CENTER;
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    }
                    else
                    {
                        cell = new PdfPCell();
                    }

                    table.AddCell(cell);

                    cell = new PdfPCell();
                    cell.Border = PdfPCell.NO_BORDER;
                    table.AddCell(cell);

                    Image imageX2 = null;
                    if (credito.FIRMA_DIG_GG != null)
                    {
                        imageX2 = Image.GetInstance(credito.FIRMA_DIG_GG);
                        imageX2.ScaleToFit(140, 50);
                        cell = new PdfPCell(imageX2);
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.VerticalAlignment = Element.ALIGN_CENTER;
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    }
                    else
                    {
                        cell = new PdfPCell();
                    }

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


    

                    cell = new PdfPCell(new Phrase("PRESIDENTE DEL DIRECTORIO\nDNI: "+credito.PD_DNI, font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.CellEvent = new CustomBorder(null, null, solid, null);
                    table.AddCell(cell);

                    cell = new PdfPCell();
                    cell.Border = PdfPCell.NO_BORDER;
                    table.AddCell(cell);

                    cell = new PdfPCell(new Phrase("GERENTE GENERAL\nDNI: " + credito.GG_DNI, font_texto));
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