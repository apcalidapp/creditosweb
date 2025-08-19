using iTextSharp.text;
using iTextSharp.text.pdf;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class DocumentoContratoCredito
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
                Font font_texto = FontFactory.GetFont("Helvetica", 11F, Font.NORMAL);
                Font font_texto_firma = FontFactory.GetFont("Helvetica", 7F, Font.NORMAL);
                Font font_texto_firma_negrita = FontFactory.GetFont("Helvetica", 7F, Font.BOLD);
                
                Font font_texto_bold = FontFactory.GetFont("Helvetica", 11F, Font.BOLD);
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
                string sMesDes = meses[nMes-1];
                string sAnio = sFechaCre.Substring(6, 4);

                string sFechaTexto = "  " + sDia + "  día(s)  del  mes  de  " + sMesDes + "  del  " + sAnio+".";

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

                texto = "Conste por el presente documento privado, el Contrato de Crédito que celebran de una parte, la DERRAMA MAGISTERIAL, con RUC 20136424867, con domicilio en la Av. Gregorio Escobedo 598, Jesús María, debidamente representada por su Gerente General, señor ";
                parrafo = new Paragraph(texto, font_texto);
                //parrafo.Add(new Chunk("REYES VALLE CESAR AUGUSTO", font_texto_bold));
                parrafo.Add(new Chunk(sGG_Nombre, font_texto_bold));
                
                parrafo.Add(new Chunk(" identificado con DNI ", font_texto));
                //parrafo.Add(new Chunk("07467938", font_texto_bold));
                parrafo.Add(new Chunk(sGG_DNI, font_texto_bold));
 

                texto = ", según poderes inscritos en la Partida N° 12043599 del Registro de Personas Jurídicas de los Registros Públicos de Lima, a quien en adelante se le denominará DERRAMA; y de la otra parte, el docente solicitante, cuya identificación, domicilio y demás datos se consignan en este documento, a quien en adelante se le denominará EL DOCENTE, en los términos y condiciones siguientes:\n"
                      + "PRIMERA: LAS PARTES: EL DOCENTE es una persona natural, que de acuerdo a los términos contenidos en el D.S. 078-65- ED y su Estatuto aprobado mediante DS 021-88- ED, y su Modificatoria según RM 371¬2001- ED, normas que crearon DERRAMA, reúne las condiciones de Docente y por lo tanto, es reconocido como sujeto de crédito de acuerdo a las normas, políticas y procedimientos crediticios de DERRAMA.\n"
                      + "DERRAMA es una institución de previsión social creada por las normas antes referidas, que presta, entre otros, el servicio de otorgamiento de créditos a docentes, los mismos que prestan servicios en los distintos niveles y modalidades del sector educación, con excepción del nivel universitario.\n"
                      + "SEGUNDA: OBJETO: Por el presente contrato, DERRAMA, declara haber aprobado la solicitud de crédito presentada por EL DOCENTE, y por lo tanto le otorga a éste, un crédito cuya moneda, importe, cronograma de pagos, plazo, tasa de interés, comisiones y gastos, se detallan en la Hoja Resumen, que se entrega a EL DOCENTE a la firma del presente Contrato y forma parte integrante de este instrumento como Anexo N° 1. En tal virtud, EL DOCENTE declara haber leído, suscrito y recibido la Hoja Resumen al momento de la suscripción del presente Contrato, encontrándose conforme con los términos y condiciones de la misma.\n" 
                      + "EL DOCENTE declara que la información proporcionada y documentos presentados en la solicitud es exacta y veraz y tiene carácter de Declaración Jurada de acuerdo a lo dispuesto en el artículo 179° de la Ley del Sistema Financiero y del Sistema de Seguros y Orgánica de la Superintendencia de Banca, Seguros y AFP - Ley N° 26702.\n"
                      + "Por su parte, EL DOCENTE se obliga a devolver el capital prestado, así como los intereses pactados y demás gastos administrativos aplicables según la Hoja de Resumen, en las cantidades y en los plazos establecidos en el cronograma de pagos.\n"
                      + "TERCERA: EMISIÓN, MODALIDAD Y VIGENCIA  DE LAS  ÓRDENES  DE  DESEMBOLSO:  DERRAMA  se";

                parrafo.Add(new Chunk(texto, font_texto));

                PdfPCell cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.SetLeading(12, 0);

                table1.AddCell(cell);


                PdfPTable table2 = new PdfPTable(columnWidths);
                table2.WidthPercentage = 100f;
                table2.DefaultCell.UseAscender = true;
                table2.DefaultCell.UseDescender = true;


                texto = "obliga a desembolsar el monto del crédito, bajo una de las siguientes modalidades: (i) efectivo, (ii) cheque de gerencia, (iii) giro bancario o transferencia bancaria y (iv) prestación de servicios o entrega de mercadería. La vigencia de dichas órdenes, se sujetará a los siguientes plazos:\n"
                      + "3.1. Tratándose de efectivo, la orden de desembolso emitida por Derrama, deberá ser presentada por EL DOCENTE para su cobro el mismo día de aprobado el crédito y antes del cierre de las operaciones diarias. EL DOCENTE se obliga a firmar un comprobante de desembolso, en señal de conformidad de haber recibido el dinero en efectivo. 3.2 Tratándose de cheque de gerencia, la orden de desembolso emitida por DERRAMA, deberá ser presentada por El DOCENTE al banco designado por DERRAMA para su cobro respectivo dentro de las 72 horas de recibida la carta de recojo.\n"
                      + "3.3 Tratándose de giro bancario o transferencia bancaria, DERRAMA autorizará el giro bancario o la transferencia bancaria, al lugar o a la cuenta que EL DOCENTE indique, dentro del plazo de 24 horas, desde la aprobación del crédito. La constancia de transferencia bancaria o giro bancario que obtenga DERRAMA, será documento suficiente para acreditar el desembolso.\n"
                      + "3.4 Tratándose de prestación de servicios o entrega de mercadería, EL DOCENTE, el mismo día de efectuada la aprobación del crédito, firmará una copia de la Boleta de Venta, emitida por la Unidad de Negocios correspondiente, en señal de conformidad, de haber recibido la mercadería y/o la prestación del servicio. A partir de dicho momento, EL DOCENTE no podrá desistir del crédito. En caso, EL DOCENTE no cumpla con realizar el cobro del dinero o recojo de la mercadería, dentro de los plazos señalados, en los párrafos precedentes, en todos los casos, serán anuladas las órdenes de desembolso y sus respectivos créditos, asumiendo EL DOCENTE el pago de los intereses y gastos administrativos que se hubieren devengado sobre el monto desembolsado durante el período en que la orden de desembolso estuvo vigente. Dicho saldo deberá ser cancelado por EL DOCENTE conforme a las Cláusulas Cuarta y Quinta del presente contrato.\n"
                      + "DERRAMA se reserva el derecho de suspender el desembolso del crédito si se produce una variación adversa en las condiciones del mercado financiero o de capitales y/o en las condiciones políticas, económicas y/o de riesgo operativo y/o legales locales y/o la situación financiera de EL DOCENTE y/o en general  las  circunstancias en las que fue  aprobado el  otorgamiento  del  crédito.   Para  el  ejercicio de este  derecho,   bastará  que   DERRAMA  remita  a EL  DOCENTE   una   comunicación   escrita   dejando";

                cell = new PdfPCell(new Phrase(texto, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.SetLeading(12, 0);

                table2.AddCell(cell);


                float[] columnWidthsx = { 3,0.1f,3 };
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

                table1 = new PdfPTable(columnWidths);
                table1.WidthPercentage = 100f;
                table1.DefaultCell.UseAscender = true;
                table1.DefaultCell.UseDescender = true;



                texto = "constancia de la suspensión del desembolso del crédito. El ejercicio de este derecho no generará responsabilidad alguna de cargo de DERRAMA, por lo que EL DOCENTE no podrá reclamar indemnización, penalidad o resarcimiento alguno por este concepto.\n"
                      + "CUARTA:  COBRO AUTOMÁTICO VÍA  DESCUENTO DE PLANILLAS O VÍA CARGO EN CUENTA. EL DOCENTE,  con su sola firma puesta en el  presente contrato y sin necesidad de otro documento adicional, autoriza voluntariamente y en forma expresa e irrevocable a DERRAMA, a efectuar la cobranza mensual de las cuotas del crédito, incluidos los meses de Julio y Diciembre, mediante descuentos automáticos a través de la Planilla Única de Remuneraciones administrada por el Ministerio de Educación, Dirección Regional de Educación, Dirección Sub Regional de Educación, Unidad de Gestión Educativa Local, Entidades Educativas Autónomas y Otros, en armonía con lo establecido en la Ley N° 28411  Ley General del Sistema Nacional de Presupuesto;  D.S. N° 004-2007-ED;  R.M. N° 0005-2007-ED;  R.J. N° 0043-2007-ED;  Directiva N° 03-2007-ME/ SG-OAG-UPER, la cual se mantendrá vigente hasta que quede cancelada la totalidad del saldo adeudado. Igualmente, EL DOCENTE autoriza a DERRAMA a efectuar la cobranza de las cuotas del crédito, con cargo a las cuentas de ahorro abiertas para el abono de sus remuneraciones en las instituciones bancarias y de ser el caso, a efectuar la cobranza a través de entidades como la Oficina de Normalización Previsional ONP y/o Municipalidades Provinciales y Distritales para lo cual, DERRAMA podrá celebrar los convenios o contratos para dicho efecto. En caso exista un cambio en la normativa vigente, el DOCENTE autoriza a DERRAMA que unifique sus deudas en una sola a efectos del cobro del saldo adeudado.\n"
                      + "QUINTA: OBLIGACIÓN DE PAGO DEL CRÉDITO: EL DOCENTE se obliga a pagar el monto del crédito, más los intereses y gastos administrativos u otros gastos que se podrían incluir y que están debidamente detallados en la Hoja Resumen. En caso no se efectúen los descuentos automáticos señalados en la cláusula Cuarta anterior, las cuotas fijas mensuales establecidas en el Cronograma de Pagos, se cancelarán en efectivo en cualquiera de las ventanillas de pago de DERRAMA en Lima - Sede Central, o provincias, en las Sedes Desconcentradas. En su defecto, EL DOCENTE se obliga a abonar los referidos importes en las cuentas recaudadoras, otras cuentas bancarias autorizadas u otros medios autorizados por DERRAMA.\n"
                      + "SEXTA: INCUMPLIMIENTO DEL PAGO DEL CRÉDITO: En caso de incumplimiento en el pago de una o más cuotas establecidas en el Anexo N° 1 del presente Contrato, DERRAMA podrá dar por vencido todos los plazos y procederá al cobro del íntegro de lo adeudado, pudiendo para tal efecto iniciar las acciones administrativas y judiciales, para el cobro íntegro de la deuda, sus intereses, costos, gastos y otros.\n"
                      + "Asimismo,  DERRAMA  podrá  dar  por  vencido  todos"; 

                cell = new PdfPCell(new Phrase(texto, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.SetLeading(12, 0);
                table1.AddCell(cell);


                table2 = new PdfPTable(columnWidths);
                table2.WidthPercentage = 100f;
                table2.DefaultCell.UseAscender = true;
                table2.DefaultCell.UseDescender = true;

                texto = "los  plazos  y  procederá  al  cobro  del  íntegro  de lo adeudado, si comprueba que cualquier, información, documentación o dato proporcionado por EL DOCENTE para sustentar u obtener el crédito otorgado  en  virtud  de  este  Contrato o cualquier otro "
                      + "crédito u operación realizada ante DERRAMA, fueran falsas o, tratándose de documentos, éstos hubieran sido adulterados o alterados.\n"
                      + "SÉPTIMA: CANCELACIÓN DEL CRÉDITO Y PAGOS ANTICIPADOS: EL DOCENTE podrá cancelar anticipadamente la totalidad de la deuda o algunas cuotas del crédito otorgado. En los pagos anticipados, ya sea por la totalidad del crédito o por algunas de las cuotas, se considerarán los intereses devengados a la fecha de cancelación, el íntegro de los gastos administrativos y el capital. Tratándose de pagos anticipados de algunas de las cuotas establecidas en el Cronograma de Pagos, primero se cancelarán las cuotas más antiguas en forma ascendente, aplicándose los importes pagados, en primer orden, a los intereses devengados, luego a los gastos administrativos y finalmente al capital. Si existiesen cuotas vencidas, éstas tendrán prioridad en su cancelación, de acuerdo a la antigüedad de la fecha de vencimiento y luego se cancelarán las cuotas pendientes por vencer. En los pagos anticipados, ya sea de la totalidad del crédito o por algunas de las cuotas, se considerará, también, el Fondo de Protección de Desgravamen.\n"
                      + "OCTAVA: FONDO DE PROTECCIÓN DE DESGRAVAMEN: Es aquel fondo constituido por DERRAMA sobre la base del aporte solidario, incluido en la cuota mensual de crédito. El fondo es creado, para cubrir el saldo insoluto de la deuda del DOCENTE que le ocurra un siniestro y que cumpla las condiciones y requisitos establecidos.\n"
                      + "8.1 APLICACIÓN DEL FONDO DE PROTECCIÓN DE DESGRAVAMEN: La aplicación de las tasas del Fondo de Protección de Desgravamen, alcanza al DOCENTE Activo, Cesante y Contratado y cubre los tipos de siniestros, como sigue: Docente Activo, aplica siniestro por fallecimiento e invalidez total y permanente; Docente Cesante y Contratado, aplica solo siniestro por fallecimiento.\n"
                      + "El Fondo de Protección de Desgravamen se aplicará al DOCENTE deudor, que al mes anterior de ocurrido el siniestro, no tengan cuotas de crédito vencidas no pagadas.\n"
                      + "En caso de producirse pagos de cuotas o cancelaciones de saldos de los créditos, a través de Caja DERRAMA y/o Cuenta Recaudadora BCP, posteriores a la fecha del siniestro, el docente deudor no será sujeto de aplicación del Fondo Protección Desgravamen, por lo que el importe recibido no será objeto de deducción alguna. Únicamente se permitirá registrar las cancelaciones de aquellas cuotas de créditos que hubieran estado en proceso de cobranza y que estuviera pendiente la confirmación del descuento por la planilla de remuneraciones  respectiva.\n"
                      + "8.2  RIESGOS  CUBIERTOS   POR  EL  FONDO   DE";

                cell = new PdfPCell(new Phrase(texto, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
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

                table1 = new PdfPTable(columnWidths);
                table1.WidthPercentage = 100f;
                table1.DefaultCell.UseAscender = true;
                table1.DefaultCell.UseDescender = true;

                table2 = new PdfPTable(columnWidths);
                table2.WidthPercentage = 100f;
                table2.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;


                texto = "PROTECCIÓN DE DESGRAVAMEN: EI FPD cubre, el saldo insoluto del crédito que el docente adeude a DERRAMA al momento del Fallecimiento o Invalidez Total   y   Permanente  por  Accidente  o  Enfermedad,"
                      + "efectuándose, previo trámite y cumplimiento de los requisitos establecidos, la aplicación directamente al FPD.\n"
                      + "8.3 TASA DE FONDO PROTECCIÓN DESGRAVAMEN (TFPD): DERRAMA aplicará las tasas mensuales, de acuerdo a cada tipo de siniestro y serán las establecidas en el Tarifario de Créditos.\n"
                      + "8.4 CUOTA FIJA DE PROTECCIÓN DESGRAVAMEN (PRIMA): Es el monto constante, resultante del fondo de protección de desgravamen, que forma parte de la cuota total del crédito y será cobrado por DERRAMA, mensualmente.\n"
                      + "8.5 COMPOSICIÓN TOTAL DE LA CUOTA DE AMORTIZACIÓN: Como parte de la cancelación o pago de las cuotas de créditos (total o parcial), se establece el orden y prioridad, para su cancelación o pago correspondiente, siguiente:\n"
                      + " a. Comisión Flat\n"
                      + " b. Cuota fija Protección Desgravamen\n"
                      + " c. Interés compensatorio.\n"
                      + " d. Capital\n"
                      + "Que se detalla en la Hoja Resumen, que se entrega a la suscripción del contrato, al DOCENTE.\n"
                      + "8.6 VIGENCIA DEL FONDO DE PROTECCIÓN DE DESGRAVAMEN: EI DOCENTE conoce y acepta que el FPD es automático y obligatorio al momento de recibirse un crédito otorgado por DERRAMA. Entra en vigencia a partir de la emisión del descuento y/o pago de la primera cuota de crédito, en cuya estructura, se encuentra establecido el fondo y termina una vez cancelado el crédito.\n"
                      + "8.7 EXCLUSIONES DEL FONDO DE PROTECCIÓN DE DESGRAVAMEN: DERRAMA no reconocerá y se excluirán de la cobertura del FPD cuando se presenten los casos siguientes:\n"
                      + "Que el saldo de la deuda, presente cuotas diferidas y/o haya sido cancelado mediante la utilización del Fondo Solidario de Contingencia para Créditos Incobrables. Que se hayan obtenidos créditos refinanciados.\n"
                      + "NOVENA: INTERESES Y GASTOS ADMINISTRATIVOS: El crédito otorgado generará intereses compensatorios, de acuerdo a la tasa efectiva anual, bajo el sistema de amortización de cuotas fijas. Asimismo, se cobrará una comisión por gastos administrativos, la cual será aplicada por única vez sobre el monto del crédito, dividido entre el número de cuotas establecidas en el Cronograma de Pagos, que se encuentra contenido en la Hoja Resumen. Las partes acuerdan expresamente que la tasa de interés compensatorio, así como el monto que corresponda pagar por comisión de gastos administrativos, estarán sujetos a variación y podrán ser modificados por DERRAMA, ya sea a través de un incremento o una reducción de tales conceptos. Queda establecido que cualquier modificación a las que se hace referencia anteriormente  será  puesta  en";

                cell = new PdfPCell(new Phrase(texto, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.SetLeading(12, 0);
                table1.AddCell(cell);


                table2 = new PdfPTable(columnWidths);
                table2.WidthPercentage = 100f;
                table2.DefaultCell.UseAscender = true;
                table2.DefaultCell.UseDescender = true;

                texto = "conocimiento de  EL DOCENTE  mediante notificación "
                      + "y/o comunicación expresa, portal institucional o por medio de avisos que se exhibirán en  la  Sede  Central y Sedes Desconcentradas de DERRAMA.\n"
                      + "EL DOCENTE declara expresamente que ha sido correcta y oportunamente instruido sobre las condiciones indicadas en la Hoja Resumen, mencionada en la cláusula Segunda del presente Contrato, en particular sobre la tasa de interés compensatorio, comisión por gastos administrativos y el costo efectivo del crédito.\n"
                      + "DECIMA: INCOBRABILIDAD DEL CRÉDITO: En caso de cese voluntario o involuntario por invalidez, fallecimiento, renuncia o separación definitiva del Magisterio, EL DOCENTE que tenga la condición de asociado, autoriza a DERRAMA para que del beneficio que le corresponda, en el momento de efectuarse la liquidación respectiva, se haga la deducción del total adeudado. Si esta liquidación resultase insuficiente, las cuotas pendientes de pago, serán canceladas, de acuerdo a las cláusulas Cuarta y Quinta de este Contrato. En caso contrario y según corresponda, el saldo deudor será cobrado de acuerdo a lo indicado en la Cláusula Décimo Primera del presente Contrato, o por otras modalidades que establezca DERRAMA. El DOCENTE que tenga la condición de asociado autoriza a DERRAMA para que del beneficio que le corresponda en el momento de efectuarse la liquidación respectiva, se haga la deducción del total o parcial adeudado y sobre el saldo se haga la reprogramación de la deuda.\n"
                      + "DÉCIMO PRIMERA: REPRESENTACIÓN DEL CRÉDITO EN TÍTULO VALOR: El presente crédito estará respaldado por un PAGARÉ incompleto suscrito por EL DOCENTE a la orden de DERRAMA. En caso de incumplimiento de las obligaciones asumidas por EL DOCENTE, DERRAMA procederá a completar dicho título valor y ponerlo ella misma a cobro, o quien se encuentre en legítima tenencia del mismo, conforme a las siguientes reglas: (i) La fecha de emisión del PAGARÉ será la fecha de suscripción del presente contrato (ii) La fecha de vencimiento del PAGARÉ será la fecha en la que DERRAMA efectúe la liquidación del total adeudado (iii) La tasa de interés compensatorio será la que corresponda a la estructura de créditos vigente al momento en que sea completado dicho título (iv) El PAGARÉ será emitido con la cláusula \"sin protesto\" y (v) El importe será el saldo deudor a cargo de EL DOCENTE, correspondiente a la fecha en que se complete el título valor, el cual incluirá los intereses compensatorios pactados, así como los gastos de cobranzas y todos los demás conceptos que resulten aplicables, de conformidad con lo establecido por el Artículo 10° de la: Ley de Títulos Valores.\n"
                      + "EL DOCENTE, declara expresamente haber recibido de DERRAMA, una copia del PAGARÉ incompleto, mencionado en el párrafo anterior, sobre el cual renuncia expresamente a la inclusión en el mismo, de la cláusula que prohíba o limite su libre negociación.\n"
                      + "Las    partes    dejan    expresa    constancia    que   de";

                cell = new PdfPCell(new Phrase(texto, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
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

                // 4
                table1 = new PdfPTable(columnWidths);
                table1.WidthPercentage = 100f;
                table1.DefaultCell.UseAscender = true;
                table1.DefaultCell.UseDescender = true;

                table2 = new PdfPTable(columnWidths);
                table2.WidthPercentage = 100f;
                table2.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;

                texto = "conformidad con el Artículo 1279° del Código Civil, la emisión, renovación, la modificación de un plazo o  del "
                      + "lugar del pago, o cualquier otro cambio accesorio de la obligación, no producirá novación.\n"
                      + "De otro lado, las partes, haciendo uso de la facultad que les confiere el Artículo 1233° del Código Civil, convienen expresamente en que la emisión y entrega del PAGARÉ o de cualquier otro título valor que constituya orden o promesa de pago, en ningún caso extinguirá la obligación primitiva, ni aun cuando éstos hubieran sido perjudicados por cualquier causa, inclusive por culpa del acreedor. Solo extinguirá la obligación primitiva cuando haya sido íntegramente cancelada la obligación.\n"
                      + "DÉCIMO SEGUNDA: CONTRATACIÓN POR MEDIOS ELECTRÓNICOS O MAGNÉTICOS: DERRAMA y el DOCENTE pactan de mutuo acuerdo, contratos a través de medios electrónicos o magnéticos, para lo cual, también a través de estos mismos medios, el DOCENTE deberá AUTORIZAR la afectación de su planilla de haberes para el pago de las cuotas del crédito. En adición a ello, y ante el eventual y posterior requerimiento de DERRAMA MAGISTERIAL, el DOCENTE se obliga a firmar - y poner huella - la CARTA DE AUTORIZACIÓN DE DESCUENTO en su versión escrita. Ante la negación  de la firma de la CARTA DE AUTORIZACIÓN DE DESCUENTO, DERRAMA queda autorizada a exigir el cobro del monto total adeudado y a la aplicación del pagaré según lo establecido en la cláusula DÉCIMA PRIMERA. DERRAMA MAGISTERIAL queda obligada, ante el requerimiento del DOCENTE, a ofrecer copia del contrato en el mismo medio en que esta haya sido pactada. Los procedimientos a los cuales puede acudir el DOCENTE para informarse del saldo, estado de cuenta o detalles del cobro del crédito, serán los mismos que aquellos que DERRAMA.\n"
                      + "DÉCIMO TERCERA: DESISTIMIENTO DEL CRÉDITO: En caso de desistimiento del crédito, EL DOCENTE deberá comunicar por escrito su decisión a DERRAMA, antes que se haya emitido la orden de desembolso respectiva. Como excepción, tratándose de créditos cuyo desembolso sea en efectivo, es decir, pago directo en las oficinas de DERRAMA, el desistimiento deberá realizarse antes de que se efectúe el desembolso del dinero. Una vez efectuado el desembolso, cualquier devolución que realice EL DOCENTE a DERRAMA, ya sea total o parcialmente, se considerará como pago anticipado, siguiendo el procedimiento indicado en la Cláusula Séptima del presente contrato.\n"
                      + "DÉCIMO CUARTA: PUBLICIDAD DE INFORMACIÓN:";

                cell = new PdfPCell(new Phrase(texto, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.SetLeading(12, 0);
                table1.AddCell(cell);


                table2 = new PdfPTable(columnWidths);
                table2.WidthPercentage = 100f;
                table2.DefaultCell.UseAscender = true;
                table2.DefaultCell.UseDescender = true;

                texto = "LA DERRAMA pondrá a disposición de  EL DOCENTE "
                      + "la información para su consulta en la Sede Central y en sus Sedes Desconcentradas, así como, a través del Portal Institucional (www.derrama.org.pe) en los que se precisará en forma cierta y correcta los términos pactados en el presente contrato, principalmente en lo que se refiere a los aspectos siguientes: a) Los conceptos de periodicidad de las comisiones y gastos; b) Las tasas de interés; c) el cálculo de intereses.\n"
                      + "DÉCIMO QUINTA: CESIÓN DE DERECHOS: DERRAMA podrá ceder la titularidad del presente crédito a una persona natural o jurídica, de acuerdo al Artículo 1206° del Código Civil.\n"
                      + "DÉCIMO SEXTA: SUSTITUCIÓN DE LA FIRMA DEL DOCENTE. En caso que EL DOCENTE adolezca de problemas psicomotrices que le impidan firmar, podrá sustituir la firma por la impresión de su huella dactilar, la cual tendrá los mismos efectos y validez para todos los fines de ley.\n"
                      + "DÉCIMO SÉTIMA: INFORMACIÓN A CENTRALES DE RIESGO Y SBS. DERRAMA se reserva el derecho de informar a las Centrales de Riesgo de Créditos Públicas y Privadas, respecto de las deudas y/o estado de los créditos otorgados a EL DOCENTE, según normas de la Superintendencia de Banca, Seguros y AFP.\n"
                      + "DÉCIMO OCTAVA: GARANTE: DERRAMA podrá solicitar, cuando lo considere pertinente, que EL DOCENTE presente un garante solidario quién además de cumplir las mismas condiciones que éste, firmará el presente contrato y un pagaré según lo señalado en la cláusula Décima.\n"
                      + "DÉCIMO NOVENA: DOMICILIO Y JURISDICCIÓN. Para todos los efectos de este Contrato, las partes señalan como su domicilio los indicados en la introducción del presente documento, lugar en que se tendrán por bien efectuadas todas las notificaciones administrativas y judiciales, para cualquier controversia derivada a la interpretación y/o ejecución del presente Contrato. Las partes renuncian al fuero de sus domicilios y se someten a la competencia de los jueces y tribunales del Distrito Judicial de Lima Centro.\n"
                      + "El   presente   Contrato   y   los   datos   de   referencias,  constituyen la expresión de la voluntad de las partes, manifestando  EL  DOCENTE  que  DERRAMA  le hizo  saber,  en  forma  previa  a  su  firma,  todas  las  condiciones  y  términos del mismo.  En  fe  de  lo  cual  y  para  su  fiel cumplimiento,  las  partes  suscriben  el  presente  Contrato  en  señal  de  conformidad,  a  los " + sFechaTexto;

                cell = new PdfPCell(new Phrase(texto, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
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
                // fin 4

                document.Add(table);
                if (!facial)
                {

                    float[] columnWidthsF = { 5, 0.3f, 5, 0.3f, 5 };
                    table = new PdfPTable(columnWidthsF);
                    table.WidthPercentage = 100f;
                    table.DefaultCell.UseAscender = true;
                    table.DefaultCell.UseDescender = true;
                    table.SpacingBefore = 10;

                    // IMAGEN
                    Image image = Image.GetInstance(credito.FIRMA_DIG_GG);
                    Image imageX = null;
                    if (credito.FIRMA_DIG_GG != null)
                    {
                        imageX = Image.GetInstance(credito.FIRMA_DIG_GG);
                        imageX.ScaleToFit(200, 50);
                        cell = new PdfPCell(imageX);
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.VerticalAlignment = Element.ALIGN_CENTER;
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.Padding = 2;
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


                    cell = new PdfPCell(new Phrase("DERRAMA MAGISTERIAL\nDNI: "+sGG_DNI, font_texto));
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

                    //
                    // IMAGEN
                    //Image image = Image.GetInstance(credito.FIRMA_DIG_GG);
                    Image imageX = null;
                    if (credito.FIRMA_DIG_GG != null)
                    {
                        imageX = Image.GetInstance(credito.FIRMA_DIG_GG);
                        imageX.ScaleToFit(200, 50);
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



                    //
                    //cell = new PdfPCell();
                    //cell.Border = PdfPCell.NO_BORDER;
                    //table.AddCell(cell);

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

                    cell = new PdfPCell(new Phrase("DERRAMA MAGISTERIAL\nDNI: "+sGG_DNI, font_texto));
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