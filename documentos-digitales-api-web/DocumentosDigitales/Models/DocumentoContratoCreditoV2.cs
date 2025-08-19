using iTextSharp.text;
using iTextSharp.text.pdf;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class DocumentoContratoCreditoV2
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


                string sGG_Nombre = credito.GG_NOMBRE;
                string sGG_DNI = credito.GG_DNI;

                /********************************************PÁGINA 1 ************************************************************/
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

                texto = "Conste por el presente documento privado el Contrato de Crédito que celebran de una parte la DERRAMA MAGISTERIAL, con RUC 20136424867, con domicilio en la Av. Gregorio Escobedo 598, Jesús María, Lima, debidamente representada por su Gerente General, señor ";
                parrafo = new Paragraph(texto, font_texto);
                //parrafo.Add(new Chunk("REYES VALLE CESAR AUGUSTO", font_texto_bold));
                parrafo.Add(new Chunk(sGG_Nombre, font_texto_bold));

                parrafo.Add(new Chunk(" identificado con DNI ", font_texto));
                //parrafo.Add(new Chunk("07467938", font_texto_bold));
                parrafo.Add(new Chunk(sGG_DNI, font_texto_bold));


                texto = ", facultado según poderes inscritos en la Partida N° 12043599 del Registro de Personas Jurídicas de los Registros Públicos de Lima, a la que en adelante se le denominará DERRAMA; y de la otra parte, el docente solicitante, cuya identificación, domicilio y demás datos se consignan en este documento, a quien en adelante se le denominará EL DOCENTE, en los términos y condiciones de las cláusulas siguientes:\n"
                      + "PRIMERA: LAS PARTES. EL DOCENTE es una persona natural, que de acuerdo a lo establecido en el D.S. 078-65-ED, así como en los Estatutos de DERRAMA aprobados mediante DS 021-88-ED y su modificatoria según RM 371-2001-ED, reúne las condiciones de docente y, por lo tanto, es sujeto de crédito de acuerdo a las normas, políticas y procedimientos crediticios de DERRAMA. DERRAMA es una institución de previsión social creada por las normas antes referidas, que presta, entre otros, el servicio de otorgamiento de créditos a docentes que prestan servicios en los distintos niveles y modalidades del sector educación, con excepción del nivel universitario.\n"
                      + "SEGUNDA: OBJETO. Por el presente contrato, DERRAMA declara haber aprobado la solicitud de crédito presentada por EL DOCENTE, y, por lo tanto, conviene en otorgarle un crédito cuya moneda, importe, cronograma de pagos, plazo, tasa de interés, comisiones y gastos se detallan en la Hoja Resumen que se entrega a EL DOCENTE a la firma del presente Contrato y que forma parte integrante del mismo. En tal virtud, EL DOCENTE declara haber leído y conocer el contenido de la Hoja Resumen al momento de la suscripción del presente contrato, encontrándose conforme con los términos y condiciones de la misma. EL DOCENTE declara que la información proporcionada y los documentos presentados en su solicitud son exactos y veraces y tienen carácter de Declaración Jurada. Por su parte, EL DOCENTE se obliga a devolver el capital prestado, así como los intereses pactados y demás conceptos aplicables según la Hoja Resumen, en las cantidades y en los plazos establecidos en el cronograma de pagos.\n"
                      + "TERCERA: EMISIÓN, MODALIDAD Y VIGENCIA DE LAS ÓRDENES DE DESEMBOLSO. DERRAMA se obliga a desembolsar el monto del crédito bajo una de las siguientes modalidades: (i) efectivo, (ii) orden de desembolso bancaria, iii) transferencia bancaria o depósito en cuenta, y (iv) prestación de servicios o entrega de mercadería. La vigencia de dichas órdenes se sujetará a los siguientes plazos:\n"
                      + "3.1 Tratándose de efectivo, EL DOCENTE deberá proceder al cobro respectivo en Caja el mismo día de aprobado el crédito y antes del cierre de las operaciones diarias. EL DOCENTE se obliga a firmar un comprobante de desembolso, en señal de conformidad de haber recibido el dinero en efectivo.\n";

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


                texto = "3.2 Tratándose de orden de desembolso bancaria, EL DOCENTE deberá acudir al banco designado para su cobro respectivo dentro de las 72 horas desde la aprobación del crédito, liberando a DERRAMA de cualquier responsabilidad que la demora en el cobro por causa imputable a EL DOCENTE pueda ocasionar.\n"
                      + "3.3 Tratándose de transferencia bancaria o depósito en cuenta, DERRAMA autorizará la transferencia bancaria o el depósito en cuenta al lugar o a la cuenta que EL DOCENTE indique, dentro del plazo máximo de 24 horas desde la aprobación del crédito, sujeto a los procedimientos propios de cada entidad bancaria. La constancia de transferencia bancaria o depósito en cuenta que obtenga DERRAMA será documento suficiente para acreditar el desembolso.\n"
                      + "3.4 Tratándose de prestación de servicios o entrega de mercadería, EL DOCENTE, el mismo día de efectuada la aprobación del crédito, firmará una copia de la Boleta de Venta emitida por la Unidad de Negocios correspondiente, como señal de conformidad de haber recibido a conformidad la mercadería y/o la prestación del servicio.\n"
                      + "DERRAMA se reserva el derecho de suspender el desembolso del crédito si se produce una variación adversa en las condiciones del mercado financiero o de capitales y/o en las condiciones políticas, económicas y/o de riesgo operativo y/o legales locales y/o la situación financiera de EL DOCENTE y/o en general las circunstancias en las que fue aprobado el otorgamiento del crédito. Para el ejercicio de este derecho, bastará que DERRAMA remita a EL DOCENTE una comunicación escrita dejando constancia de la suspensión del desembolso del crédito. El ejercicio de este derecho no generará responsabilidad a DERRAMA en tanto las causales de la suspensión sean atribuibles a EL DOCENTE, o se deban a eventos de caso fortuito, fuerza mayor o variaciones adversas que modifiquen sustancialmente las condiciones en que el crédito fue aprobado.\n"
                      + "CUARTA: COBRO AUTOMÁTICO VÍA DESCUENTO DE PLANILLAS O VÍA CARGO EN CUENTA. EL DOCENTE, con su sola firma puesta en el presente contrato y sin necesidad de otro documento adicional, autoriza voluntariamente y en forma expresa e irrevocable a DERRAMA, a efectuar la cobranza mensual de las cuotas del crédito, incluidos los meses de Julio y Diciembre, mediante descuentos automáticos a través de la Planilla Única de Remuneraciones administrada por el Ministerio de Educación, Dirección Regional de Educación, Dirección Sub Regional de Educación, Unidad de Gestión Educativa Local, Entidades Educativas Autónomas y Otros, en armonía con lo establecido en la Ley General del Sistema Nacional de Presupuesto y sus normas complementarias o conexas; autorización que mantendrá vigente hasta que quede cancelada la totalidad del saldo adeudado. Igualmente, EL DOCENTE autoriza a DERRAMA a efectuar la cobranza de las cuotas del crédito con cargo a las cuentas de ahorro abiertas para el abono de sus remuneraciones en las instituciones bancarias y, de ser el caso, a efectuar la cobranza a través de otras entidades públicas o privadas, para lo cual, DERRAMA, podrá celebrar los convenios o contratos que estime convenientes.\n"
                     /* + "EL DOCENTE declara conocer y aceptar que el cobro automático vía descuento en planillas o cargo en cuenta de otras instituciones bancarias dependerá de la viabilidad y disponibilidad de la entidad que administre la planilla de EL DOCENTE a través de los sistemas que disponga para tal efecto. En ese sentido, si por alguna razón o causa ajena a la DERRAMA, no se pueda ejecutar el cobro o cargo mensual de las cuotas del crédito, EL DOCENTE deberá cancelar la cuota del crédito correspondiente a la fecha del vencimiento del plazo. La DERRAMA no será responsable de la imposibilidad de cobro automático de la cuota por causas atribuibles a la entidad que administra la planilla del DOCENTE o la institución financiera en la cual se realiza el cargo en cuenta.\n"
                      + "EL DOCENTE acepta que, durante la vigencia del presente contrato, la DERRAMA podrá modificar el cronograma de pagos vigente de acuerdo con lo dispuesto en el numeral 6.4 del Decreto Supremo 010-2014-EF en los casos en que se verifique que la cuota mensual no ha sido abonada a DERRAMA o que no ha podido realizar el cobro automático o cargo en cuenta del DOCENTE por motivos ajenos al DOCENTE. Para estos casos, EL DOCENTE autoriza de forma expresa y previa a la DERRAMA a modificar el plazo de financiamiento de la deuda pendiente de pago, en tanto se verifique que, a la fecha de vencimiento de pago, no se realizó el abono respectivo a la cuota mensual pactada. En el referido caso, el desplazamiento de la cuota se efectuará sin realizar el cobro en el mes desplazado y sin que ello genere penalidad alguna, generándose un nuevo cronograma de pago donde se exprese la ampliación del plazo del préstamo y dicho cronograma se encontrará a disposición de EL DOCENTE a través de los canales de atención de las oficinas de Lima (Sede Central y Agencias) y provincias (Oficinas Desconcentradas), así como del acceso a través de su Portal Institucional (www.derrama.org.pe) y otros que la DERRAMA ponga a disposición de EL DOCENTE a los cinco (05) días útiles de realizada la reprogramación. En los eventos descritos en el presente párrafo,  el DOCENTE puede pagar la cuota correspondiente dentro del plazo establecido, podrá realizarlo y no utilizar el beneficio del desplazamiento de cuota cuya finalidad es evitar que se vea afectado mediante el cobro de intereses moratorios y el deterioro de su calidad crediticia.\n"
                      */;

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

                document.NewPage();
                /********************************************PÁGINA 2 ************************************************************/
                table1 = new PdfPTable(columnWidths);
                table1.WidthPercentage = 100f;
                table1.DefaultCell.UseAscender = true;
                table1.DefaultCell.UseDescender = true;



                texto = "EL DOCENTE declara conocer y aceptar que el cobro automático vía descuento en planillas o cargo en cuenta de otras instituciones bancarias dependerá de la viabilidad y disponibilidad de la entidad que administre la planilla de EL DOCENTE a través de los sistemas que disponga para tal efecto. En ese sentido, si por alguna razón o causa ajena a la DERRAMA, no se pueda ejecutar el cobro o cargo mensual de las cuotas del crédito, EL DOCENTE deberá cancelar la cuota del crédito correspondiente a la fecha del vencimiento del plazo. La DERRAMA no será responsable de la imposibilidad de cobro automático de la cuota por causas atribuibles a la entidad que administra la planilla del DOCENTE o la institución financiera en la cual se realiza el cargo en cuenta.\n"
                      + "EL DOCENTE acepta que, durante la vigencia del presente contrato, la DERRAMA podrá modificar el cronograma de pagos vigente de acuerdo con lo dispuesto en el numeral 6.4 del Decreto Supremo 010-2014-EF en los casos en que se verifique que la cuota mensual no ha sido abonada a DERRAMA o que no ha podido realizar el cobro automático o cargo en cuenta del DOCENTE por motivos ajenos al DOCENTE. Para estos casos, EL DOCENTE autoriza de forma expresa y previa a la DERRAMA a modificar el plazo de financiamiento de la deuda pendiente de pago, en tanto se verifique que, a la fecha de vencimiento de pago, no se realizó el abono respectivo a la cuota mensual pactada. En el referido caso, el desplazamiento de la cuota se efectuará sin realizar el cobro en el mes desplazado y sin que ello genere penalidad alguna, generándose un nuevo cronograma de pago donde se exprese la ampliación del plazo del préstamo y dicho cronograma se encontrará a disposición de EL DOCENTE a través de los canales de atención de las oficinas de Lima (Sede Central y Agencias) y provincias (Oficinas Desconcentradas), así como del acceso a través de su Portal Institucional (www.derrama.org.pe) y otros que la DERRAMA ponga a disposición de EL DOCENTE a los cinco (05) días útiles de realizada la reprogramación. En los eventos descritos en el presente párrafo,  el DOCENTE puede pagar la cuota correspondiente dentro del plazo establecido, podrá realizarlo y no utilizar el beneficio del desplazamiento de cuota cuya finalidad es evitar que se vea afectado mediante el cobro de intereses moratorios y el deterioro de su calidad crediticia.\n"
                      + "QUINTA: INTERESES Y COMISION UNICA. El crédito otorgado generará intereses compensatorios desde la fecha de desembolso, de acuerdo a la Tasa Efectiva Anual (TEA),  bajo el sistema de amortización de cuotas fijas.\n"
                      + "Asimismo, se cobrará la Comisión Única constituida por los gastos administrativos, el aporte al Fondo Solidario de Contingencia para Créditos Incobrables (FSC) y/u otros gastos debidamente detallados en la ";
                parrafo = new Paragraph(texto, font_texto);
                parrafo.Add(new Chunk("Hoja Resumen", font_texto_cursiva));
                texto = ", la misma que será aplicada por única vez sobre el monto del crédito, y dividida entre el número de cuotas establecidas en el cronograma de pagos que se encuentra contenido en la";
                parrafo.Add(new Chunk(texto, font_texto));
                parrafo.Add(new Chunk(" Hoja Resumen. ", font_texto_cursiva));
                texto = "Las partes acuerdan expresamente que, tanto la tasa de interés compensatorio como el monto correspondiente a la Comisión Única, estarán sujetos a variación y podrán ser modificados por DERRAMA, ya sea a través de un incremento o una reducción de tales conceptos. Queda establecido que cualquier modificación a la que se hace referencia anteriormente será puesta en conocimiento de EL DOCENTE mediante notificaciones, esquelas, correo electrónico y/u otros medios que prueben";
                    
                parrafo.Add(new Chunk(texto, font_texto));
                /*
                 * 
                texto = "fehacientemente su recepción.\nDe no estar conforme con las modificaciones establecidas por DERRAMA, respecto de las tasas de interés, la Comisión Única, los gastos u otras condiciones del Contrato, EL DOCENTE podrá solicitar la resolución del Contrato comunicando su decisión por escrito a DERRAMA. En tal caso, EL DOCENTE deberá cancelar previamente el saldo pendiente de su Crédito.\n"
                      + "SEXTA: FONDO DE PROTECCIÓN DE DESGRAVAMEN. El Fondo de Protección de Desgravamen (FPD) está constituido por la contribución solidaria de EL DOCENTE por este concepto, la cual se carga por única vez al momento del desembolso del crédito, y se prorratea entre el número de cuotas pactado de acuerdo a la tasa establecida en la ";
                parrafo.Add(new Chunk(texto, font_texto));
                parrafo.Add(new Chunk("Hoja Resumen. ", font_texto_cursiva));
                texto = "Dicho Fondo cubre el saldo insoluto de la deuda, incluyendo capital, intereses y comisión única de EL DOCENTE. El FPD cubre a: i) Docentes Activos, en caso de fallecimiento o invalidez total y permanente por accidente o enfermedad; y ii) a Docentes Cesantes y/o Contratados solo en caso de fallecimiento. El FPD solo será aplicable siempre que: i) el crédito no presente cuotas impagas 30 días antes de la fecha de la Resolución de Cese emitida por el Ministerio de Educación, con excepción de aquellas que anteriormente a dicha fecha se encontraran en proceso de cobranza, y ii) EL DOCENTE no tenga en trámite solicitud de cese por invalidez ante el Ministerio de Educación presentada con anterioridad al otorgamiento del crédito. El FPD no será aplicable en caso el saldo de la deuda presente cuotas diferidas, y/o haya sido cancelado en aplicación del Fondo Solidario de Contingencia para Créditos Incobrables y/o sea un crédito refinanciado. El FPD no será aplicado en caso de producirse, con posterioridad a la fecha de ocurrencia del siniestro, pago de cuotas o cancelación del saldo deudor del crédito, sea mediante abono en caja de DERRAMA, cuentas recaudadoras, otras cuentas bancarias autorizadas, u otros medios de pago autorizados por DERRAMA.\n";
                parrafo.Add(new Chunk(texto, font_texto));
                texto = "Los requisitos para la activación del FPD, que el docente declara conocer en su condición de asociado, se encuentran establecidos en el Portal Institucional de DERRAMA.\n";
                parrafo.Add(new Chunk(texto, font_texto));
                parrafo.Add(new Chunk("(www.derrama.org.pe/principal/categoria/invalidez/246/c-246).", font_texto_cursiva_9));
                */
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

                texto = " fehacientemente su recepción.\nDe no estar conforme con las modificaciones establecidas por DERRAMA, respecto de las tasas de interés, la Comisión Única, los gastos u otras condiciones del Contrato, EL DOCENTE podrá solicitar la resolución del Contrato comunicando su decisión por escrito a DERRAMA. En tal caso, EL DOCENTE deberá cancelar previamente el saldo pendiente de su Crédito.\n"
                      + "SEXTA: FONDO DE PROTECCIÓN DE DESGRAVAMEN. El Fondo de Protección de Desgravamen (FPD) está constituido por la contribución solidaria de EL DOCENTE por este concepto, la cual se carga por única vez al momento del desembolso del crédito, y se prorratea entre el número de cuotas pactado de acuerdo a la tasa establecida en la ";
               
                parrafo = new Paragraph(texto, font_texto);
                parrafo.Add(new Chunk("Hoja Resumen. ", font_texto_cursiva));
                texto = "Dicho Fondo cubre el saldo insoluto de la deuda, incluyendo capital, intereses y comisión única de EL DOCENTE. El FPD cubre a: i) Docentes Activos, en caso de fallecimiento o invalidez total y permanente por accidente o enfermedad; y ii) a Docentes Cesantes y/o Contratados solo en caso de fallecimiento. El FPD solo será aplicable siempre que: i) el crédito no presente cuotas impagas 30 días antes de la fecha de la Resolución de Cese emitida por el Ministerio de Educación, con excepción de aquellas que anteriormente a dicha fecha se encontraran en proceso de cobranza, y ii) EL DOCENTE no tenga en trámite solicitud de cese por invalidez ante el Ministerio de Educación presentada con anterioridad al otorgamiento del crédito. El FPD no será aplicable en caso el saldo de la deuda presente cuotas diferidas, y/o haya sido cancelado en aplicación del Fondo Solidario de Contingencia para Créditos Incobrables y/o sea un crédito refinanciado. El FPD no será aplicado en caso de producirse, con posterioridad a la fecha de ocurrencia del siniestro, pago de cuotas o cancelación del saldo deudor del crédito, sea mediante abono en caja de DERRAMA, cuentas recaudadoras, otras cuentas bancarias autorizadas, u otros medios de pago autorizados por DERRAMA.\n";
                parrafo.Add(new Chunk(texto, font_texto));
                texto = "Los requisitos para la activación del FPD, que el docente declara conocer en su condición de asociado, se encuentran establecidos en el Portal Institucional de DERRAMA.\n";
                parrafo.Add(new Chunk(texto, font_texto));
                parrafo.Add(new Chunk("(www.derrama.org.pe/principal/categoria/invalidez/246/c-246).", font_texto_cursiva_9));

                texto = "\nSÉPTIMA: INFORMACIÓN CONTENIDA EN  LA HOJA RESUMEN. EL DOCENTE declara expresamente conocer la información contenida en la "; 
                parrafo.Add(new Chunk(texto, font_texto));
                parrafo.Add(new Chunk("Hoja Resumen", font_texto_cursiva));
                texto = " mencionada en la Cláusula Segunda del presente Contrato, en particular sobre la Tasa de Costo Efectivo Anual (TCEA) y sus componentes (tasa de interés compensatorio, la Comisión Única y el FPD).\n";
                parrafo.Add(new Chunk(texto, font_texto));
                texto = "OCTAVA: REPRESENTACIÓN DEL CRÉDITO EN TÍTULO VALOR. El presente crédito está representado por un PAGARÉ incompleto, suscrito por EL DOCENTE a la orden de DERRAMA. En caso de incumplimiento  de las obligaciones asumidas por EL DOCENTE, DERRAMA procederá a completar dicho título valor y ponerlo a cobro por si, o quien se encuentre en legítima tenencia del mismo. La emisión del PAGARÉ se rige por lo siguiente: (i) El número del pagaré será el mismo que el del contrato de crédito; (ii) la fecha de emisión del PAGARÉ será la fecha de suscripción del presente contrato; (iii) la fecha de vencimiento del PAGARÉ será la fecha que DERRAMA considere adecuada para el efectivo ejercicio de las acciones cambiarias requeridas sobre el total adeudado; (iv) la tasa de interés compensatorio será la que corresponda a ";
                parrafo.Add(new Chunk(texto, font_texto));

                /*texto = "la estructura de créditos vigente.\n";
                parrafo.Add(new Chunk(texto, font_texto));
                parrafo.Add(new Chunk(" (Tarifario de Crédito) ", font_texto_cursiva));
                texto = "al momento en que sea completado dicho título; (v) el PAGARÉ será emitido con la cláusula \"sin protesto\"; (vi) el importe será el saldo deudor a cargo de EL DOCENTE, correspondiente a la fecha en que se complete el título valor, el cual incluirá los intereses compensatorios pactados, así como los gastos de cobranzas y todos los demás conceptos que resulten aplicables, de conformidad con lo establecido por el Artículo 10º de la Ley de Títulos Valores, y (vii) DERRAMA podrá transferir el pagaré a terceros, sea en propiedad o en procuración. EL DOCENTE, declara expresamente haber recibido de DERRAMA una copia del PAGARÉ incompleto mencionado en el párrafo anterior, renunciando expresamente a la inclusión en el mismo de cualquier cláusula que prohíba o limite su libre transferencia o endoso.\n";
                parrafo.Add(new Chunk(texto, font_texto));
                texto = "Las partes dejan expresa constancia que de conformidad con el Artículo 1279º del Código Civil, la emisión, renovación, modificación del plazo o del lugar del pago o cualquier otro cambio accesorio de la obligación, no producirán novación.\n"
                    + "Las partes, haciendo uso de la facultad que les confiere el Artículo 1233º del Código Civil, convienen expresamente en que la emisión y entrega del PAGARÉ o de cualquier otro título valor que constituya orden o promesa de pago, en ningún caso extinguirá la obligación primitiva, aún en caso éstos hubieran sido perjudicados por cualquier causa, inclusive por culpa del acreedor. Solo se extinguirá la obligación primitiva cuando haya sido íntegramente cancelada la obligación.\n"
                    + "NOVENA: CUOTAS EN PROCESO DE COBRANZA. Durante la ejecución del contrato podrán generarse cuotas en proceso de cobranza, entendidas como aquellas que habiendo sido enviadas a cobro por DERRAMA a las entidades señaladas en la cláusula Cuarta para ser descontadas a través de la planilla única de remuneraciones de EL DOCENTE, se mantengan pendientes de ser abonadas a DERRAMA por éstas a la fecha de cierre mensual del cronograma de pagos del crédito."
                    ;
                parrafo.Add(new Chunk(texto, font_texto));*/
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

                document.NewPage();
                /******************************************** PÁGINA 3 ************************************************************/
                table1 = new PdfPTable(columnWidths);
                table1.WidthPercentage = 100f;
                table1.DefaultCell.UseAscender = true;
                table1.DefaultCell.UseDescender = true;

             

                texto = "la estructura de créditos vigente ";
                parrafo = new Paragraph(texto, font_texto);
                parrafo.Add(new Chunk(" (Tarifario de Crédito) ", font_texto_cursiva));
                texto = "al momento en que sea completado dicho título; (v) el PAGARÉ será emitido con la cláusula \"sin protesto\"; (vi) el importe será el saldo deudor a cargo de EL DOCENTE, correspondiente a la fecha en que se complete el título valor, el cual incluirá los intereses compensatorios pactados, así como los gastos de cobranzas y todos los demás conceptos que resulten aplicables, de conformidad con lo establecido por el Artículo 10º de la Ley de Títulos Valores, y (vii) DERRAMA podrá transferir el pagaré a terceros, sea en propiedad o en procuración. EL DOCENTE, declara expresamente haber recibido de DERRAMA una copia del PAGARÉ incompleto mencionado en el párrafo anterior, renunciando expresamente a la inclusión en el mismo de cualquier cláusula que prohíba o limite su libre transferencia o endoso.\n";
                parrafo.Add(new Chunk(texto, font_texto));
                texto = "Las partes dejan expresa constancia que de conformidad con el Artículo 1279º del Código Civil, la emisión, renovación, modificación del plazo o del lugar del pago o cualquier otro cambio accesorio de la obligación, no producirán novación.\n"
                    + "Las partes, haciendo uso de la facultad que les confiere el Artículo 1233º del Código Civil, convienen expresamente en que la emisión y entrega del PAGARÉ o de cualquier otro título valor que constituya orden o promesa de pago, en ningún caso extinguirá la obligación primitiva, aún en caso éstos hubieran sido perjudicados por cualquier causa, inclusive por culpa del acreedor. Solo se extinguirá la obligación primitiva cuando haya sido íntegramente cancelada la obligación.\n"
                    + "NOVENA: CUOTAS EN PROCESO DE COBRANZA. Durante la ejecución del contrato podrán generarse cuotas en proceso de cobranza, entendidas como aquellas que habiendo sido enviadas a cobro por DERRAMA a las entidades señaladas en la cláusula Cuarta para ser descontadas a través de la planilla única de remuneraciones de EL DOCENTE, se mantengan pendientes de ser abonadas a DERRAMA por éstas a la fecha de cierre mensual del cronograma de pagos del crédito."
                    ;
                parrafo.Add(new Chunk(texto, font_texto));


                texto = "Dichas cuotas serán acreditadas como pagadas en la fecha en que se realice el abono por parte de dichas entidades a DERRAMA. De existir cuotas en proceso de cobranza en caso EL DOCENTE realice pagos parciales o totales del crédito, DERRAMA, previa verificación de que no existe deuda vigente, procederá a su devolución.\n";
                parrafo.Add(new Chunk(texto, font_texto));
                texto = "DÉCIMA: OBLIGACIÓN DE PAGO DEL CRÉDITO. EL DOCENTE pagará el importe del crédito otorgado más los intereses compensatorios, la Comisión Única y el Fondo de Protección de Desgravamen (FPD), cuyos montos están detallados en la ";
                parrafo.Add(new Chunk(texto, font_texto));
                parrafo.Add(new Chunk("Hoja Resumen. ", font_texto_cursiva));
                texto = "Los pagos que realice EL DOCENTE se aplicarán en el orden siguiente: i) Comisión Única; ii) Fondo de Protección de Desgravamen (FPD); iii) Interés compensatorio, y iv) Capital. En caso no se efectúen oportunamente los descuentos automáticos señalados en la cláusula Cuarta, las cuotas fijas mensuales establecidas en el cronograma de pagos deberán ser pagadas por EL DOCENTE en efectivo en cualquiera de las ventanillas de pago de DERRAMA en Lima (Sede Central y Agencias), o en provincias (Oficinas Desconcentradas). En su defecto, EL DOCENTE se obliga a abonar los referidos importes en las cuentas recaudadoras, otras cuentas bancarias autorizadas u otros medios autorizados por DERRAMA. En caso contrario, EL DOCENTE incurrirá en mora automática desde el día siguiente al de la respectiva fecha      ";
                parrafo.Add(new Chunk(texto, font_texto));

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

                texto = "de vencimiento de dicha(s) cuota(s) sin necesidad de requerimiento, quedando facultada DERRAMA al cobro de intereses moratorios.\n"
                    + "DÉCIMO PRIMERA: PAGO ANTICIPADO/ADELANTO DE CUOTAS. Los pagos anticipados podrán ser realizados por EL DOCENTE en cualquier oportunidad y cuantas veces lo estime conveniente, debiendo ser por montos superiores a dos cuotas del Crédito, incluyendo aquella exigible en el período. En caso que el pago sea por un monto menor o igual a dos cuotas, éste se considerará como adelanto de cuotas.\n"
                    + "En los pagos anticipados, ya sea por la totalidad del crédito o por algunas de las cuotas, se considerarán los intereses compensatorios  a la fecha de pago, el íntegro de la Comisión Única, el íntegro del Fondo de Protección de Desgravamen (FPD) y el capital. Tratándose de pagos anticipados de algunas de las cuotas establecidas en el cronograma de pagos, primero se cancelarán las cuotas por vencer, a partir de la última, en forma ascendente, aplicándose los importes pagados, en primer orden, a la Comisión Única, al Fondo de Protección de Desgravamen (FPD), a los intereses compensatorios, y finalmente al capital. Si existiesen cuotas vencidas, éstas tendrán prioridad en su pago, de acuerdo a la antigüedad de la fecha de vencimiento. Para dicho efecto, EL DOCENTE deberá comunicar por escrito su voluntad para realizar el pago y ceñirse al procedimiento establecido para efectuar la cancelación anticipada, sin pago de penalidad alguna. DERRAMA, en defecto de comunicación por parte de EL DOCENTE, aplicará cualquier pago anticipado recibido de éste, reduciendo el número de cuotas.\n"
                    + "DÉCIMO SEGUNDA: INCUMPLIMIENTO DE PAGO. En caso de incumplimiento en el pago de una o más cuotas del Crédito de acuerdo al cronograma de pagos establecido en la";
                parrafo = new Paragraph(texto, font_texto);
                parrafo.Add(new Chunk(" Hoja Resumen, ", font_texto_cursiva));
                texto = "EL DOCENTE autoriza expresamente a DERRAMA a hacerse cobro de ésta(s), aplicándola(s) al monto acumulado de sus aportes, en el orden de imputación establecido en la Cláusula Decima. Alternativamente y a sólo criterio de DERRAMA, ésta podrá dar por vencidos "
                      + "todos los plazos y procederá al cobro del íntegro de lo adeudado, pudiendo para tal efecto iniciar las acciones administrativas y judiciales necesarias para el cobro del íntegro de la deuda, sus intereses, costos, gastos y otros.\n"
                      + "En caso DERRAMA no realice el descuento en la Planilla de EL DOCENTE en la fecha o período correspondiente (cuota/mes), este último autoriza de manera expresa a DERRAMA a descontar en forma adicional a la cuota del periodo en proceso, un importe mayor, con la finalidad de amortizar el saldo vencido, y sin exceder el límite permitido por las normas aplicables.\n";
                parrafo.Add(new Chunk(texto, font_texto));
                texto = "DÉCIMO TERCERA: VERACIDAD DE LA INFORMACION EL DOCENTE declara que la documentación, información, o datos proporcionados por él a DERRAMA para la evaluación, sustentación y/ o aprobación del crédito otorgado es verdadera y fidedigna. DERRAMA podrá resolver el contrato y dar por vencidos todos los plazos, procediendo al cobro del íntegro de lo adeudado si comprueba que dicha información o documentación o dato proporcionados por EL DOCENTE para sustentar u obtener el crédito otorgado en virtud de este Contrato o cualquier otro crédito u operación realizada ante DERRAMA, fueran falsos o, tratándose de documentos, éstos hubieran sido adulterados o alterados.\n";
                parrafo.Add(new Chunk(texto, font_texto));
                /*    
                texto = "DÉCIMO CUARTA: REFINANCIACIÓN DEL CRÉDITO. Las solicitudes de refinanciación del crédito, presentadas por EL DOCENTE a DERRAMA, serán evaluadas teniendo en cuenta, entre otros parámetros, la capacidad de pago de EL DOCENTE. En caso DERRAMA apruebe la solicitud de refinanciación, EL DOCENTE deberá suscribir los documentos que contengan las nuevas condiciones aplicables al crédito refinanciado.\n"
                      + "DÉCIMO QUINTA: INCOBRABILIDAD DEL CRÉDITO. En caso de cese voluntario o involuntario por invalidez, fallecimiento, renuncia o separación definitiva del Magisterio, EL DOCENTE autoriza a DERRAMA para que, en el momento de efectuarse la liquidación de Beneficios Previsionales respectiva, y salvo el supuesto de aplicación del FPD previsto en la cláusula Sexta, ésta aplique a la deducción parcial o total del saldo pendiente del crédito vigente. Si esta liquidación resultase insuficiente, las cuotas pendientes de pago serán canceladas de acuerdo a lo establecido en las Cláusulas Cuarta y Décima de este Contrato, sin perjuicio de aplicar a solo criterio de DERRAMA lo establecido en la Cláusula Octava para su cobro, o mediante otras modalidades que establezca DERRAMA. \n"
                      + "DÉCIMO SEXTA: DESISTIMIENTO DEL CRÉDITO. En caso de desistimiento del crédito, EL DOCENTE deberá comunicar por escrito su decisión a DERRAMA antes que se haya emitido la orden de desembolso bancaria, la transferencia bancaria o el depósito en cuenta respectivos, de ser el caso. Como excepción, tratándose de créditos cuyo desembolso sea en efectivo, es decir, mediante pago directo en alguna de las oficinas de DERRAMA, el desistimiento deberá realizarse antes de que se efectúe el desembolso del dinero. Una vez concretado el desembolso, cualquier devolución que realice EL DOCENTE a DERRAMA, sea de manera total o parcial, se considerará como pago anticipado, siguiendo el procedimiento indicado en la Cláusula Décimo Primera del presente contrato.\n"
                      + "DÉCIMO SÉPTIMA: NULIDAD. En caso que una o más de las estipulaciones pactadas en el presente contrato devengan en nulas por haberlo declarado así la Ley";
                */
                //cell = new PdfPCell(new Phrase(texto, font_texto));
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

                document.NewPage();

                /********************************************PÁGINA 4 ************************************************************/
                table1 = new PdfPTable(columnWidths);
                table1.WidthPercentage = 100f;
                table1.DefaultCell.UseAscender = true;
                table1.DefaultCell.UseDescender = true;

                texto = "DÉCIMO CUARTA: REFINANCIACIÓN DEL CRÉDITO. Las solicitudes de refinanciación del crédito, presentadas por EL DOCENTE a DERRAMA, serán evaluadas teniendo en cuenta, entre otros parámetros, la capacidad de pago de EL DOCENTE. En caso DERRAMA apruebe la solicitud de refinanciación, EL DOCENTE deberá suscribir los documentos que contengan las nuevas condiciones aplicables al crédito refinanciado.\n"
                      + "DÉCIMO QUINTA: INCOBRABILIDAD DEL CRÉDITO. En caso de cese voluntario o involuntario por invalidez, fallecimiento, renuncia o separación definitiva del Magisterio, EL DOCENTE autoriza a DERRAMA para que, en el momento de efectuarse la liquidación de Beneficios Previsionales respectiva, y salvo el supuesto de aplicación del FPD previsto en la cláusula Sexta, ésta aplique a la deducción parcial o total del saldo pendiente del crédito vigente. Si esta liquidación resultase insuficiente, las cuotas pendientes de pago serán canceladas de acuerdo a lo establecido en las Cláusulas Cuarta y Décima de este Contrato, sin perjuicio de aplicar a solo criterio de DERRAMA lo establecido en la Cláusula Octava para su cobro, o mediante otras modalidades que establezca DERRAMA. \n"
                      + "DÉCIMO SEXTA: DESISTIMIENTO DEL CRÉDITO. En caso de desistimiento del crédito, EL DOCENTE deberá comunicar por escrito su decisión a DERRAMA antes que se haya emitido la orden de desembolso bancaria, la transferencia bancaria o el depósito en cuenta respectivos, de ser el caso. Como excepción, tratándose de créditos cuyo desembolso sea en efectivo, es decir, mediante pago directo en alguna de las oficinas de DERRAMA, el desistimiento deberá realizarse antes de que se efectúe el desembolso del dinero. Una vez concretado el desembolso, cualquier devolución que realice EL DOCENTE a DERRAMA, sea de manera total o parcial, se considerará como pago anticipado, siguiendo el procedimiento indicado en la Cláusula Décimo Primera del presente contrato.\n"
                      + "DÉCIMO SÉPTIMA: NULIDAD. En caso que una o más de las estipulaciones pactadas en el presente contrato devengan en nulas por haberlo declarado así la Ley";
                parrafo = new Paragraph(texto, font_texto);

                texto = "aplicable, dicha nulidad se restringirá únicamente a dichas cláusulas, y siempre que sean separables del contrato, manteniéndose vigentes las demás.\n"
                      + "DÉCIMO OCTAVA: DEVOLUCIÓN DE DINERO. En caso DERRAMA deba efectuar una devolución de dinero a EL DOCENTE, ésta podrá realizarse: i) en efectivo, debiéndose acercar EL DOCENTE al canal de atención presencial más cercano, o ii) a través de depósito en cuenta bancaria del Banco de la Nación o, de ser el caso, en aquella en la cual reciba sus haberes.\n";
                parrafo.Add(new Chunk(texto, font_texto));
                texto = "DÉCIMO NOVENA: PUBLICIDAD DE INFORMACIÓN. LA DERRAMA mantiene a disposición de EL DOCENTE la información para su consulta en las oficinas de Lima (Sede Central y Agencias) y provincias (Oficinas Desconcentradas), así como a través de su Portal Institucional (";
                parrafo.Add(new Chunk(texto, font_texto));
                parrafo.Add(new Chunk("www.derrama.org.pe", font_texto_cursiva));
                texto = "), precisándose de forma cierta y correcta los términos referidos a los aspectos siguientes: a) Los conceptos de periodicidad de las comisiones y gastos; b) las tasas de interés; c) el cálculo de intereses, y d) los requisitos para la aplicación del Fondo de Protección de Desgravamen (FPD).\n"
                + "VIGÉSIMA: ACEPTACIÓN DEL CONTRATO POR PARTE DEL DOCENTE. EL DOCENTE declara su aceptación a los términos y condiciones del presente contrato y de todos los ";
                
                parrafo.Add(new Chunk(texto, font_texto));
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
                texto = "demás documentos relacionados, a través de i) su firma manuscrita; ii) su firma biométrica facial, u  iii) otros medios electrónicos o magnéticos. En caso que EL DOCENTE adolezca de algún impedimento físico que no le permita aceptar el crédito mediante su firma, podrá sustituirla por la impresión de su huella dactilar, la cual tendrá los mismos efectos y validez para todos los fines de ley.\n"
                      + "VIGÉSIMO PRIMERA: CONTRATACIÓN POR MEDIOS ELECTRÓNICOS Y/O MAGNÉTICOS. DERRAMA y EL DOCENTE reconocen de mutuo acuerdo, que el presente contrato puede ser suscrito a través de medios electrónicos y/o magnéticos, para lo cual, también a través de estos mismos medios, el DOCENTE deberá autorizar la afectación de su planilla de haberes para el pago de las cuotas del crédito. En adición a ello y ante el eventual y posterior requerimiento de DERRAMA, EL DOCENTE se obliga a firmar –y poner su huella dactilar– los documentos internos que autorizan los descuentos por convenio, en su versión impresa. Ante la negación de la firma de dichos documentos, DERRAMA queda autorizada a exigir el cobro del monto total adeudado y a utilizar el respectivo pagaré según lo establecido en la cláusula Octava. DERRAMA queda obligada, ante el requerimiento de EL DOCENTE, a ofrecer copia del contrato en el mismo medio en que éste haya sido pactado. Los medios a través de los cuales puede acceder EL DOCENTE para informarse sobre el saldo, estado de cuenta o detalles del cobro del crédito, serán los que DERRAMA ponga a su disposición.\n"
                      + "VIGÉSIMO SEGUNDA: INFORMACIÓN A CENTRALES DE RIESGO Y SBS. DERRAMA se reserva el derecho de informar a las Centrales de Riesgo de Crédito públicas y/o privadas, respecto de las deudas y/o estado de los créditos otorgados a EL DOCENTE, según las normas de la Superintendencia de Banca, Seguros y AFP, así como la Ley de Protección de Datos Personales.\n"
                      + "VIGÉSIMO TERCERA: GARANTE. DERRAMA podrá solicitar, cuando lo considere pertinente, que EL DOCENTE presente un garante solidario quién, además de cumplir las mismas condiciones que éste, firmará el presente contrato y un pagaré según lo señalado en la cláusula Octava.\n"
                      + "VIGÉSIMO CUARTA: COMPROMISO ANTICORRUPCION Las partes se comprometen y obligan a no ofrecer u obtener ningún beneficio inapropiado o acto de corrupción o soborno en relación a la negociación, conclusión o cumplimiento de este contrato, que constituya violación a las leyes anti soborno y anticorrupción aplicables.\n"
                      + "VIGÉSIMO QUINTA: PROTECCIÓN DE DATOS PERSONALES. En cumplimiento de la Ley N° 29733, Ley de Protección de Datos Personales, su Reglamento aprobado por el Decreto Supremo N° 0016-2024-JUS y demás normativa aplicable, las partes declaran que el tratamiento de los datos personales de EL DOCENTE en el marco del presente contrato será realizado por la Derrama Magisterial (DM), identificada con R.U.C. N° 20136424867, con domicilio en Av. Gregorio Escobedo 598, Distrito de Jesús María, provincia y departamento de Lima. LA DERRAMA administra un banco de datos personales denominado \"DOCENTES DM CREDITOS\", registrado ante la Autoridad Nacional de Protección de Datos Personales con el Código RNPDP 09924, en el cual se almacena la información proporcionada por EL DOCENTE con la finalidad de evaluar, otorgar y administrar los productos financieros contratados, realizar gestiones de cobranza y recuperación de deuda, remitir comunicaciones sobre el ";
                    /*    
                    "estado del crédito y cumplir con las disposiciones legales en materia financiera y tributaria. Los datos personales tratados incluyen información identificativa, de contacto y financiera, tales como nombres y apellidos, documento de identidad, dirección, correo electrónico, número telefónico, ingresos, historial crediticio y cualquier otro dato relevante para la evaluación del crédito y su posterior gestión. Dichos datos son indispensables para la ejecución del contrato y cumplimiento de obligaciones legales. Los datos personales serán conservados durante el tiempo necesario para la ejecución de la relación contractual y, posteriormente, por el período requerido por las normas contables, tributarias y de prevención de lavado de activos. Una vez vencido dicho plazo, serán eliminados, salvo que una normativa específica exija su conservación.\n"
                      + "Para fines de gestión del crédito, DM compartirá sus datos con los siguientes proveedores de servicios a nivel nacional o internacional (https://www.derrama.org.pe/politicas-de-proteccion-de-datos-personales/). DM vela por la integridad y seguridad de los datos personales transferidos a estos proveedores mediante el establecimiento de cláusulas contractuales que los obligan a adoptar las medidas de seguridad exigidas por La Ley y con ello garantizar el buen uso y la protección de los datos personales. Además, podrá compartir sus datos con entidades públicas o privadas únicamente cuando exista un requerimiento legal, judicial o administrativo, emitido en el ejercicio de las potestades legales de la autoridad competente.\n"
                      + "EL DOCENTE tiene derecho a solicitar el acceso, actualización, rectificación, inclusión, supresión, oposición al tratamiento de sus datos personales y revocación de su consentimiento. Para ejercer estos derechos, deberá enviar una solicitud escrita al correo protecciondatos@derrama.org.pe, indicando su nombre, apellidos, domicilio de notificación, copia de su DNI o Pasaporte y la petición concreta. En caso de no recibir respuesta, podrá presentar una reclamación ante la Autoridad Nacional de Protección de Datos Personales. LA DERRAMA garantiza la seguridad, confidencialidad e integridad de los datos personales conforme a la normativa vigente y se compromete a adoptar medidas técnicas y organizativas adecuadas para prevenir accesos no autorizados, pérdidas o alteraciones.\n"
                      + "VIGÉSIMO SEXTA: DOMICILIO Y JURISDICCIÓN. Para todos los efectos de este Contrato, las partes señalan como su domicilio los indicados en la introducción del presente documento, lugares en los que se tendrán por bien efectuadas todas las notificaciones entre las partes derivadas de la interpretación y/o ejecución del presente Contrato. Las partes renuncian al fuero de sus domicilios y se someten a la competencia de los jueces y tribunales del Distrito Judicial de Lima Centro.\n"
                      + "El presente Contrato y los documentos que en él se mencionan constituyen la expresión de la voluntad de las partes, declarando EL DOCENTE haber tomado pleno y completo conocimiento de su contenido previamente a su suscripción. Sin perjuicio de la documentación y operatividad que aplican sobre el desembolso pactado, EL DOCENTE declara conocer que el presente contrato es uno de mutuo dinerario, regido en todo lo no establecido en él por el Título V del Código Civil.\n\n"
                      + "En fé de lo cual y para su fiel cumplimiento, las partes suscriben el presente Contrato en señal de conformidad a los" + sFechaTexto*/;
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

                /********************************************PÁGINA 5 ************************************************************/
                document.NewPage();
                table1 = new PdfPTable(columnWidths);
                table1.WidthPercentage = 100f;
                table1.DefaultCell.UseAscender = true;
                table1.DefaultCell.UseDescender = true;

                texto = "estado del crédito y cumplir con las disposiciones legales en materia financiera y tributaria. Los datos personales tratados incluyen información identificativa, de contacto y financiera, tales como nombres y apellidos, documento de identidad, dirección, correo electrónico, número telefónico, ingresos, historial crediticio y cualquier otro dato relevante para la evaluación del crédito y su posterior gestión. Dichos datos son indispensables para la ejecución del contrato y cumplimiento de obligaciones legales. Los datos personales serán conservados durante el tiempo necesario para la ejecución de la relación contractual y, posteriormente, por el período requerido por las normas contables, tributarias y de prevención de lavado de activos. Una vez vencido dicho plazo, serán eliminados, salvo que una normativa específica exija su conservación.\n"
                  + "Para fines de gestión del crédito, DM compartirá sus datos con los siguientes proveedores de servicios a nivel nacional o internacional (https://www.derrama.org.pe/politicas-de-proteccion-de-datos-personales/). DM vela por la integridad y seguridad de los datos personales transferidos a estos proveedores mediante el establecimiento de cláusulas contractuales que los obligan a adoptar las medidas de seguridad exigidas por La Ley y con ello garantizar el buen uso y la protección de los datos personales. Además, podrá compartir sus datos con entidades públicas o privadas únicamente cuando exista un requerimiento legal, judicial o administrativo, emitido en el ejercicio de las potestades legales de la autoridad competente.\n"
                  + "EL DOCENTE tiene derecho a solicitar el acceso, actualización, rectificación, inclusión, supresión, oposición al tratamiento de sus datos personales y revocación de su consentimiento. Para ejercer estos derechos, deberá enviar una solicitud escrita al correo protecciondatos@derrama.org.pe, indicando su nombre, apellidos, domicilio de notificación, copia de su DNI o Pasaporte y la petición concreta. En caso de no recibir respuesta, podrá presentar una reclamación ante la Autoridad Nacional de Protección de Datos Personales. LA DERRAMA garantiza la seguridad, confidencialidad e integridad de los datos personales conforme a la normativa vigente y se compromete a adoptar medidas técnicas y organizativas adecuadas para prevenir accesos no autorizados, pérdidas o alteraciones.\n";
                  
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
                texto = "VIGÉSIMO SEXTA: DOMICILIO Y JURISDICCIÓN. Para todos los efectos de este Contrato, las partes señalan como su domicilio los indicados en la introducción del presente documento, lugares en los que se tendrán por bien efectuadas todas las notificaciones entre las partes derivadas de la interpretación y/o ejecución del presente Contrato. Las partes renuncian al fuero de sus domicilios y se someten a la competencia de los jueces y tribunales del Distrito Judicial de Lima Centro.\n"
                  + "El presente Contrato y los documentos que en él se mencionan constituyen la expresión de la voluntad de las partes, declarando EL DOCENTE haber tomado pleno y completo conocimiento de su contenido previamente a su suscripción. Sin perjuicio de la documentación y operatividad que aplican sobre el desembolso pactado, EL DOCENTE declara conocer que el presente contrato es uno de mutuo dinerario, regido en todo lo no establecido en él por el Título V del Código Civil.\n\n"
                  + "En fé de lo cual y para su fiel cumplimiento, las partes suscriben el presente Contrato en señal de conformidad a los " + sFechaTexto;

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
                /******************************************** FIRMA ************************************************************/
                
                
               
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
                        imageX.ScaleToFit(300, 50);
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
                    image.ScaleToFit(45, 180);

                    float[] column_widths = { 3, 1.5f };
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


                    float[] columnWidthsF = { 2.8f, 0.4f, 3, 0.4f, 2.2f, 0.4f, 3.4f };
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
                        imageX.ScaleToFit(300, 50);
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