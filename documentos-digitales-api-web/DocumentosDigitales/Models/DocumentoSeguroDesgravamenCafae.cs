using iTextSharp.text;
using iTextSharp.text.pdf;
using Org.BouncyCastle.Utilities;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web;
using System.Xml.Linq;

namespace DocumentosDigitales.Models
{
    public class DocumentoSeguroDesgravamenCafae
    {
        readonly log4net.ILog log = log4net.LogManager.GetLogger(
            System.Reflection.MethodBase.GetCurrentMethod().DeclaringType
        );
        public MemoryStream crearSeguroDesgravamenPdf(CreditoEntity credito, bool facial = false)
        {
            MemoryStream arrayOutputStream_o = new MemoryStream();
            Document document = new Document(PageSize.A4);
            try
            {
                LineDash solid = new SolidLine();
                solid.setLineaWidth(0.8f);

                document.SetMargins(20, 20, 10, 5);
                PdfWriter writer = PdfWriter.GetInstance(document, arrayOutputStream_o);
                HeaderNAPageEventV3 pageEvent = new HeaderNAPageEventV3();
                writer.PageEvent = pageEvent;
                document.Open();

                Font font_titulo = new Font(FontFactory.GetFont("Verdana", 14).BaseFont, 14, Font.BOLDITALIC);
                Font font_titulo_bold = FontFactory.GetFont("Verdana", 14F, Font.BOLD);
                Font font_texto_11 = FontFactory.GetFont("Verdana", 11F, Font.BOLD);
                Font font_texto = FontFactory.GetFont("Verdana", 10F, Font.NORMAL);
                Font font_texto_bold = FontFactory.GetFont("Verdana", 10F, Font.BOLD);
                Font font_texto_bold_9 = FontFactory.GetFont("Verdana", 9F, Font.BOLD);
                Font font_texto_cursiva = FontFactory.GetFont("italic", 10F, Font.ITALIC);
                Font font_texto_cursiva_9 = FontFactory.GetFont("Helvetica", 9F, Font.ITALIC);
                Font font_texto_firma = FontFactory.GetFont("Helvetica", 7F, Font.NORMAL);
                Font font_texto_firma_negrita = FontFactory.GetFont("Helvetica", 7F, Font.BOLD);
                Font font_texto_9 = FontFactory.GetFont("Helvetica", 9F, Font.NORMAL);
                Font font_Datos = FontFactory.GetFont("Helvetica", 9F, Font.NORMAL);
                Font font_Datos_bold = FontFactory.GetFont("Helvetica", 9F, Font.BOLD);
                Font font_Datos_Dir = FontFactory.GetFont("Helvetica", 7F, Font.NORMAL);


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
                
                //Pagina 1 -copia 1
                crearPaginaInicial(document, "CLIENTE", credito);

                //Pagina 1 -copia 2
                document.NewPage();
                crearPaginaInicial(document, "CAFAE- SE", credito); 

                //Pagina 1 -copia 3
                document.NewPage();
                crearPaginaInicial(document, "CORREDORA", credito); 



                //Pagina 2
                document.NewPage();
                float[] columnWidthsCuerpo = { 0.3f, 6 };
                PdfPTable tableCuerpo = new PdfPTable(columnWidthsCuerpo);
                tableCuerpo.WidthPercentage = 100f;
                tableCuerpo.DefaultCell.UseAscender = true;
                tableCuerpo.DefaultCell.UseDescender = true;
                tableCuerpo.SpacingAfter = 6;
                tableCuerpo.SpacingBefore = 10;

                PdfPCell cell = new PdfPCell(new Phrase("El seguro cubre el riesgo de muerte accidental hasta por un (01) año luego de producido un accidente cubierto bajo esta Póliza. En este caso, es condición esencial para que surja la responsabilidad de la COMPAÑÍA que la muerte sobreviniente sea efecto directo de las lesiones originadas por el accidente.\n", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);

                cell = new PdfPCell(new Phrase("La COMPAÑÍA cubrirá el fallecimiento que pueda resultar de un accidente sobrevenido al tratar de salvar vidas humanas.\n\n", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4; 
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);


                Paragraph parrafo = new Paragraph();
                parrafo.Add(new Chunk("°", font_texto_bold).SetTextRise(-2.5f));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Invalidez Total y Permanente por Enfermedad: ", font_texto_bold));
                parrafo.Add(new Chunk("La COMPAÑÍA pagará la suma asegurada establecida en el presente documento, si el ASEGURADO sufriera alguna enfermedad que fuera la causa de su Invalidez Total y Permanente. Es condición para hacer efectiva la cobertura que se cumpla lo siguiente:\n", font_texto));
                parrafo.Add(new Chunk("(i)    que la invalidez ocurra antes que el ASEGURADO cumpla la edad máxima de permanencia establecida en la\n       Solicitud-Certificado;\n", font_texto));
                parrafo.Add(new Chunk("(ii)   que el seguro principal esté vigente a la fecha de ocurrido el siniestro,\n", font_texto));
                parrafo.Add(new Chunk("(iii)  que la causa de la invalidez no se encuentre comprendida dentro de las exclusiones del seguro.\n\n", font_texto));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("°", font_texto_bold).SetTextRise(-2.5f));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Invalidez Total y Permanente por Accidente: ", font_texto_bold));
                parrafo.Add(new Chunk("La COMPAÑÍA pagará la suma asegurada establecida en el presente documento, si el ASEGURADO sufriera algún accidente que fuera la causa de su Invalidez Total y Permanente. Es condición para hacer efectiva la cobertura que se cumpla lo siguiente:\n", font_texto));
                parrafo.Add(new Chunk("(i)    que el accidente que da origen a la invalidez ocurra antes que el ASEGURADO cumpla la edad máxima de\n       permanencia,\n", font_texto));
                parrafo.Add(new Chunk("(ii)   que la Cobertura Principal esté vigente a la fecha de ocurrido el siniestro, y\n", font_texto));
                parrafo.Add(new Chunk("(iii)  que la causa de la invalidez no se encuentre comprendida dentro de las exclusiones del seguro.\n\n", font_texto));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                cell = new PdfPCell(new Phrase("Es condición esencial para que surja la responsabilidad de la COMPAÑÍA que la Invalidez Total y Permanente sea consecuencia de las lesiones originadas por un accidente. La COMPAÑÍA cubrirá la Invalidez Total y Permanente que pueda resultar de un accidente sobrevenido al tratar de salvar vidas humanas.\n\n", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);



                cell = new PdfPCell(new Phrase("Definiciones", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.BackgroundColor = BaseColor.LIGHT_GRAY;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Accidente: ", font_texto_bold));
                parrafo.Add(new Chunk("Suceso imprevisto, involuntario, repentino y fortuito, causado por medios externos y de un modo violento, que afecta el organismo del ASEGURADO, ocasionándole lesiones manifestadas por contusiones o heridas visibles y también los casos de lesiones internas o inmersión, reveladas por los exámenes correspondientes.", font_texto));
                parrafo.Add(new Chunk("No se consideran como Accidentes los llamados “accidentes médicos”: infarto de miocardio, edema agudo, trombosis, ataque epiléptico, apoplejías, congestiones, síncopes, vértigos, accidente cerebro vascular; así como los casos de negligencia o impericia médica. Tampoco será considerado como Accidente aquellos sucesos origina- dos como repercusión o como consecuencia de eventos, episodios o crisis de estos llamados “accidentes médicos”.", font_texto_bold));

                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                cell.SetLeading(1.5f, 1);
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Enfermedades preexistentes: ", font_texto_bold));
                parrafo.Add(new Chunk("cualquier condición de alteración del estado de salud diagnosticada por un profesional médico colegiado, conocida por el ASEGURADO o su dependiente y no resuelta en el momento previo a la contratación del seguro.\n\n", font_texto));

                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Capacidad de Trabajo: ", font_texto_bold));
                parrafo.Add(new Chunk("Capacidad del ASEGURADO para realizar los actos esenciales de cualquier ocupación para la cual esté razonablemente preparado de acuerdo con su educación, capacitación o experiencia. Lo anterior será evaluado tomando en consideración las Normas para la evaluación y calificación del grado de Invalidez del Sistema Privado de Pensiones, regulado por la Resolución No. 232-98-EF/SAFP y/o sus normas modificatorias y/o complementarias.\n\n", font_texto));

                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Enfermedad: ", font_texto_bold));
                parrafo.Add(new Chunk("Alteración o desviación del estado fisiológico en una o varias partes del cuerpo, por causas en general conocidas, manifestada por síntomas y signos característicos, y cuya evolución es más o menos previsible.\n\n", font_texto));

                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Invalidez Total y Permanente por Accidente: ", font_texto_bold));
                parrafo.Add(new Chunk("A efectos de esta cobertura se considera que el Asegurado se encuentra en situación de Invalidez Total y Permanente si a consecuencia de un Accidente presenta una pérdida o disminución de su fuerza física o intelectual igual o superior a dos tercios (2/3) de su capacidad de trabajo, siempre que el carácter de tal incapacidad sea reconocida y formalizada por las entidades competentes.\n\n", font_texto));

                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Invalidez Total y Permanente por Enfermedad: ", font_texto_bold));
                parrafo.Add(new Chunk("A efectos de esta cobertura se considera que el Asegurado se encuentra en situación de Invalidez Total y Permanente si a consecuencia de una Enfermedad presenta una pérdida o disminución de su fuerza física o intelectual igual o superior a dos tercios (2/3) de su capacidad de trabajo, siempre que el carácter de tal incapacidad sea reconocida y formalizada por las entidades competentes.\n\n", font_texto));

                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Saldo Deudor: ", font_texto_bold));
                parrafo.Add(new Chunk("Es el capital que el ASEGURADO adeuda al CONTRATANTE. También llamado Saldo Insoluto.", font_texto));

                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);

                document.Add(tableCuerpo);

                
                //Pagina 3        
                document.NewPage();
                tableCuerpo = null;
                tableCuerpo = new PdfPTable(columnWidthsCuerpo);
                tableCuerpo.WidthPercentage = 100f;
                tableCuerpo.DefaultCell.UseAscender = true;
                tableCuerpo.DefaultCell.UseDescender = true;
                tableCuerpo.SpacingAfter = 6;
                tableCuerpo.SpacingBefore = 10;

                cell = new PdfPCell(new Phrase("Suma Asegurada", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.BackgroundColor = BaseColor.LIGHT_GRAY;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("El Saldo Insoluto de la deuda a la fecha en que se produce el siniestro; ", font_texto));
                parrafo.Add(new Chunk("con un límite máximo asegurable de S/ 100,000 por Asegurado. (Incluye intereses compensatorios, moratorios, portes, comisiones u otros gastos).\n\n", font_texto_bold));

                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("El límite máximo asegurable aplica para la sumatoria de una o varias Solicitudes-Certificado adquiridas por el mismo ASEGURADO con LA COMPAÑÍA.\n\n", font_texto_bold));

                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);

                cell = new PdfPCell(new Phrase("Prima Comercial y Forma de Pago", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.BackgroundColor = BaseColor.LIGHT_GRAY;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Tasa Comercial Mensual por Crédito\n", font_texto_bold));
                parrafo.Add(new Chunk("Tasa Neta Mensual sobre saldo insoluto: 0.0422%\n", font_texto));
                parrafo.Add(new Chunk("Tasa Bruta Mensual sobre saldo insoluto: 0.0435%\n\n", font_texto));

                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Cálculo de la Prima Comercial:", font_texto_bold).SetUnderline(1, -1.5f));
                parrafo.Add(new Chunk(" La prima comercial será calculada de la siguiente manera:\n", font_texto));
                parrafo.Add(new Chunk("Prima Comercial (*) = Tasa Bruta Mensual * Suma Asegurada\n", font_texto));

                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Periodicidad de Pago: ", font_texto_bold));
                parrafo.Add(new Chunk("Pago Mensual\n", font_texto));
                parrafo.Add(new Chunk("Forma de Pago: ", font_texto_bold));
                parrafo.Add(new Chunk("Con cargo al crédito\n", font_texto));

                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("La prima comercial incluye:\n", font_texto));
                parrafo.Add(new Chunk("Pago Mensual\n", font_texto));
                parrafo.Add(new Chunk("Cargos por la comercialización de seguros a través de la bancaseguros u otro comercializador: 12.00%", font_texto));

                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("(*) El presente producto no se encuentra afecto a IGV", font_texto));

                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);


                cell = new PdfPCell(new Phrase("Exclusiones", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.BackgroundColor = BaseColor.LIGHT_GRAY;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);

                cell = new PdfPCell(new Phrase("Se excluye de la cobertura del presente seguro, la muerte del ASEGURADO que ocurra como consecuencia de o en relación a:", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Para las Cobertura de Muerte Natural y Muerte Accidental", font_texto_bold).SetUnderline(1, -1.5f));

                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("a)", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Enfermedades preexistentes al inicio del seguro, entendiéndose como tales cualquier condición de alteración del estado de salud diagnosticada por un profesional médico colegiado, conocida por el ASEGURADO o su dependiente y no resuelta en el momento previo a la contratación del seguro.", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("b)", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Suicidio consciente y voluntario dentro de los dos (02) primeros años de vigencia del Seguro.", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("c)", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Guerra, invasión, hostilidades u operaciones bélicas con o sin declaración de guerra, guerra civil, revolución, rebelión, insurrección, poder militar o usurpado, ley marcial.", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("d)", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Servicio militar o policial de cualquier índole, tanto en tiempo de paz como en tiempo de guerra.", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("e)", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Liberación súbita de energía atómica, radiación nuclear o contaminación radioactiva (controlada o no).", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("f)", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Ataques terroristas con armas no convencionales: nucleares, biológicas, químicas y radiactivas (NBQR).", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("g)", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Pena de muerte o participación activa del ASEGURADO en cualquier acto delictivo o en actos violatorios de leyes o reglamentos; duelo concertado; en peleas o riñas, salvo en aquellos casos en que se establezca judicialmente o a través de indicios razonables (en caso de fallecimiento del ASEGURADO) como legítima defensa; así como en huelgas, motín, conmoción civil, daño malicioso, vandalismo y terrorismo.", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("h)", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Viajes aeronáuticos que haga el ASEGURADO en calidad de pasajero en vuelos de itinerarios no fijos ni regulares.", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("i)", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Participación como conductor o acompañante en carreras o ensayos de velocidad o resistencia de automóviles, motocicletas, lanchas a motor o avionetas.", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("j)", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Participación en deportes notoriamente peligrosos tales. Ejemplos: inmersión y caza submarina, monta - ñismo, ala delta, paracaidismo, parapente, saltos al vacío desde puntos elevados, esquí acuático y sobre nieve, boxeo, rugby, futbol americano, carreras de caballo, corrida de toros y cacería de fieras, salvo que sean declarados en la Solicitud de Seguro y durante la vigencia del seguro y sean expresamente aceptados por LA COMPAÑÍA en las Condiciones Particulares de la Póliza o Solicitud-Certificado, previo pago de la extra prima que corresponda.", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("k)", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Los accidentes que se produzcan bajo la influencia de alcohol, drogas y/o estupefacientes, salvo cuando EL ASEGURADO hubiera sido sujeto pasivo en el acontecimiento que produjo el fallecimiento. Para la aplicación de esta exclusión se tomará como referencia las disposiciones legales vigentes en relación al límite máximo aceptable de 0.5 gramos de alcohol por litro de sangre al momento de un accidente de tránsito, así como el ratio de 0.15 gramos de alcohol por litro de sangre como promedio de metabolización del alcohol por el organismo por hora. Este ratio se aplicará al lapso transcurrido entre la hora del accidente y la hora del examen obligatorio de dosaje. Esta exclusión es aplicable a cualquier accidente, no está referida únicamente al accidente de tránsito.", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                document.Add(tableCuerpo);

                
                //Pagina 4      
                document.NewPage();
                tableCuerpo = null;
                tableCuerpo = new PdfPTable(columnWidthsCuerpo);
                tableCuerpo.WidthPercentage = 100f;
                tableCuerpo.DefaultCell.UseAscender = true;
                tableCuerpo.DefaultCell.UseDescender = true;
                tableCuerpo.SpacingAfter = 6;
                tableCuerpo.SpacingBefore = 10;

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Para la cobertura de Invalidez Total y Permanente por Enfermedad: ", font_texto_bold).SetUnderline(1, -1.5f));
                parrafo.Add(new Chunk("Serán de aplicación las exclusiones a), e), f) y l) indicadas para las coberturas de Muerte Natural y Accidental. Asimismo, se excluirá el abuso de drogas, estupefacientes y/o alcohol.", font_texto_bold));

                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Para la cobertura de Invalidez Total y Permanente por Accidente: ", font_texto_bold).SetUnderline(1, -1.5f));
                parrafo.Add(new Chunk("Serán de aplicación las exclusiones c), d), e), f), g), h), i), j) y k) indicadas para las coberturas de Muerte Natural y Accidental. Asimismo, se excluirán las lesiones autoinfligidas.\n\n", font_texto_bold));

                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);


                cell = new PdfPCell(new Phrase("Medios de Comunicación Pactados", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.BackgroundColor = BaseColor.LIGHT_GRAY;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Comunicaciones físicas, electrónicas o telefónicas, salvo que la norma disponga un medio de comunicación específico.\n\n", font_texto_bold));

                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);


                cell = new PdfPCell(new Phrase("Derecho de Resolver el Contrato sin Expresión de Causa", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.BackgroundColor = BaseColor.LIGHT_GRAY;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("De acuerdo con el Artículo 18° de las Cláusulas Generales de Contratación Comunes a los Seguros de Vida, el ASEGURADO puede resolver el contrato de manera unilateral y sin expresión de causa mediante comunicación escrita.", font_texto_bold));

                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);


                cell = new PdfPCell(new Phrase("Derecho de Arrepentimiento", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.BackgroundColor = BaseColor.LIGHT_GRAY;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("El ASEGURADO tiene derecho de arrepentimiento para resolver la Solicitud-Certificado, sin expresión de causa ni penalidad alguna. Este derecho se podrá ejercer dentro de los quince (15) días calendarios siguientes a la fecha de recepción de la Solicitud-Certificado ", font_texto_bold));
                parrafo.Add(new Chunk("en el caso que ésta no sea condición para contratar operaciones crediticias, ", font_texto_bold).SetUnderline(1, -1.5f));
                parrafo.Add(new Chunk("debiendo la COMPAÑÍA devolver el monto de la prima recibida. Para tal fin, el ASEGURADO que quiera hacer valer su derecho de resolver la Solicitud-Certificado, podrá emplear los mismos mecanismos de forma, lugar y medios que usó para la contratación del Seguro. Dicha devolución la efectuará la COMPAÑÍA a los treinta (30) días de haber realizado la solicitud.\n\n", font_texto_bold));

                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.SetLeading(1.5f, 1);
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);


                cell = new PdfPCell(new Phrase("Derecho del Contratante de Aceptar o No Modificaciones a las Condiciones Contractuales durante la Vigencia del Contrato", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.BackgroundColor = BaseColor.LIGHT_GRAY;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("El CONTRATANTE tiene derecho a ser informado sobre las modificaciones a las condiciones contractuales que le proponga la COMPAÑÍA, durante la vigencia del contrato.\n", font_texto_bold));
                parrafo.Add(new Chunk("La COMPAÑÍA está obligada a comunicar por escrito al CONTRATANTE sobre la modificación que quisiera realizar, quien tiene derecho a analizar la propuesta y tomar una decisión dentro de los (30) días calendarios siguientes contados desde que recibió la comunicación.\n\n", font_texto_bold));

                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);


                cell = new PdfPCell(new Phrase("Modificaciones al Vencimiento del Plazo de Vigencia para el caso de Contratos de Renovación Automática", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.BackgroundColor = BaseColor.LIGHT_GRAY;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("En los seguros grupales, la COMPAÑÍA proporcionará la documentación suficiente al CONTRATANTE para que él ponga en conocimiento de los asegurados las modificaciones que se hayan incorporado en el contrato.\n", font_texto_bold));
                parrafo.Add(new Chunk("La COMPAÑÍA podrá modificar los términos y condiciones de la Póliza de seguros de renovación automática, incluyendo el monto de la prima, para lo cual deberá cursar aviso por escrito al CONTRATANTE detallando las modificaciones en caracteres destacados, con una anticipación no menor de cuarenta y cinco (45) días previos al vencimiento del contrato. El CONTRATANTE tiene un plazo de treinta (30) días calendario previos al venci - miento del contrato para manifestar por escrito su rechazo a la propuesta. En caso contrario se entienden aceptadas las nuevas condiciones propuestas por la COMPAÑÍA. En este último caso, la COMPAÑÍA emitirá la póliza consignando en caracteres destacados las modificaciones.\n", font_texto_bold));
                parrafo.Add(new Chunk("En el caso de seguros grupales la COMPAÑÍA deberá proporcionar la documentación suficiente al CONTRATANTE y este deberá poner en conocimiento de los ASEGURADOS, las modificaciones que se hayan incorpora - do en el contrato.\n\n", font_texto_bold));

                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                cell.SetLeading(1.5f,1);
                tableCuerpo.AddCell(cell);


                cell = new PdfPCell(new Phrase("Aviso de Siniestro y Procedimiento para Solicitar Cobertura", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.BackgroundColor = BaseColor.LIGHT_GRAY;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("1)", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Aviso del siniestro:", font_texto_bold).SetUnderline(1, -1.5f));
                parrafo.Add(new Chunk(" CONTRATANTE y/o los beneficiarios deberá(n) dar aviso a la COMPAÑÍA por cualquiera de los medios de comunicación pactados de la ocurrencia del siniestro, en un plazo no mayor a treinta (30) días calendario desde el conocimiento del mismo, o de conocido el beneficio, o después de dicho plazo, tan pronto como sea posible, siempre y cuando el retraso obedezca a motivos de fuerza mayor, caso fortuito o imposibilidad de hecho, a cuyos efectos le será de aplicación lo previsto en el numeral 20.11 del artículo 20° de las Cláusulas Generales de Contratación Comunes a los Seguros de Vida.", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("2)", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Documentos:", font_texto_bold).SetUnderline(1, -1.5f));
                parrafo.Add(new Chunk(" Posteriormente, para la Solicitud de Cobertura, deberá(n) presentar en las oficinas de la COMPAÑÍA o COMERCIALIZADOR los siguientes documentos (en original o certificación de reproducción", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                document.Add(tableCuerpo);

                
                //Pagina 5
                document.NewPage();
                float[] columnWidthsCuerpox = { 0.3f, 0.3f, 6 };
                tableCuerpo = null;
                tableCuerpo = new PdfPTable(columnWidthsCuerpox);
                tableCuerpo.WidthPercentage = 100f;
                tableCuerpo.DefaultCell.UseAscender = true;
                tableCuerpo.DefaultCell.UseDescender = true;
                tableCuerpo.SpacingAfter = 6;
                tableCuerpo.SpacingBefore = 10;


                parrafo = new Paragraph();
                parrafo.Add(new Chunk(" ", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("notarial -antes copia legalizada). El CONTRATANTE y/o los beneficiarios podrá(n) presentar los documentos en cualquier momento, sin plazo límite especifico, pero antes del plazo de prescripción establecido por la normatividad vigente:", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk(" ", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("En caso de Muerte Natural:", font_texto_bold).SetUnderline(1, -1.5f));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk(" ", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.FixedHeight = 18;
                cell.Padding = 4;
                
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("a)", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.FixedHeight = 18;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Documento de identidad del ASEGURADO, en caso lo tenga en su poder.", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.FixedHeight = 18;
                tableCuerpo.AddCell(cell);

                
                parrafo = new Paragraph();
                parrafo.Add(new Chunk(" ", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("b)", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Acta o Partida de Defunción;", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk(" ", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("c)", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Certificado Médico de Defunción completo;", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk(" ", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("d)", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Estado de Cuenta del préstamo a la fecha de ocurrencia del siniestro, emitido por EL CONTRATANTE.", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk(" ", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("e)", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Documento médico en el que conste la fecha de diagnóstico de la enfermedad que desencadenó el fallecimiento.", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk(" ", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("f)", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Historia Clínica en copia fedateada y foliada por la institución de salud.", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk(" ", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("En caso Muerte Accidental, adicionalmente se deberá presentar:", font_texto_bold).SetUnderline(1, -1.5f));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk(" ", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("a)", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Copia Certificada del Atestado Policial Completo (**),", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk(" ", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("b)", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Protocolo de Necropsia completo,", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk(" ", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("c)", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Resultado de Dosaje Etílico y/o Resultado de Análisis Toxicológico; según corresponda.", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk(" ", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("En caso de muerte presunta del ASEGURADO, ésta deberá acreditarse conforme a las disposiciones legales vigentes.", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;   
                tableCuerpo.AddCell(cell);



                parrafo = new Paragraph();
                parrafo.Add(new Chunk(" ", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("En caso de Invalidez Total y Permanente por Enfermedad:", font_texto_bold).SetUnderline(1, -1.5f));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk(" ", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("a)", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Documento de identidad del ASEGURADO y/o solicitante, según corresponda;", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk(" ", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("b)", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Certificado de Discapacidad o Dictamen de Grado de Invalidez, otorgado por los hospitales de los ministerios de Salud, de Defensa o del Interior, o también por el Seguro Social de Salud (EsSalud), u otra entidad autorizada para emitir dicho documento, en el cual se declare la condición de Invalidez Total y Permanente por Enfermedad;", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk(" ", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("c)", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Formato de Declaración Médica suscrita por el médico tratante;", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk(" ", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("d)", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Historia Clínica en copia fedateada y foliada por la institución de salud (en caso el formato Declaración Médica no fuese suficiente para evaluar el siniestro); y", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk(" ", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("e)", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Estado de Cuenta del préstamo a la fecha de ocurrencia del siniestro, emitido por EL CONTRATANTE.", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk(" ", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("f)", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Entrevista al ASEGURADO, en caso de ser requerido por la COMPAÑIA", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);



                parrafo = new Paragraph();
                parrafo.Add(new Chunk(" ", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("En caso de Invalidez Total y Permanente por Accidente:", font_texto_bold).SetUnderline(1, -1.5f));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk(" ", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("a)", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Documento de identidad del ASEGURADO, en caso lo tenga en su poder.", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk(" ", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("b)", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Copia Certificada del Atestado Policial Completo, según corresponda;", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk(" ", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("c)", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Resultado de Análisis Toxicológico; según corresponda.", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk(" ", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("d)", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Certificado de Discapacidad o Dictamen de Grado de Invalidez otorgado por los hospitales de los ministerios de Salud, de Defensa o del Interior, o también por el Seguro Social de Salud (EsSalud), u otra entidad autorizada para emitir dicho documento, en el cual se declare la condición de Invalidez Total y Permanente por Accidente.", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk(" ", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("e)", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Formato de Declaración Médica suscrita por el médico tratante;", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk(" ", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("f)", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Historia Clínica en copia fedateada y foliada por la institución de salud (en caso el formato Declaración Médica no fuese suficiente para evaluar el siniestro);", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk(" ", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("g)", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Estado de Cuenta del préstamo a la fecha de ocurrencia del siniestro, emitido por EL CONTRATANTE;", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk(" ", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("h)", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Dosaje etílico, en caso de accidente de tránsito.", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk(" ", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("i)", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Entrevista al ASEGURADO, en caso de ser requerido por la COMPAÑÍA.", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("En todos los casos, la COMPAÑÍA se reserva el derecho de ejecutar una prueba de polígrafo en la fecha establecida para la entrevista la cual deberá ejecutarse dentro primeros 20 días desde que se entrega la información completa establecida en póliza.", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 3;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("La COMPAÑÍA tendrá un plazo máximo de treinta (30) días contados desde la recepción completa de los documentos antes indicados, para aprobar o rechazar la solicitud de cobertura; salvo que solicite una prórroga al ASEGURADO para realizar nuevas investigaciones y obtener evidencias relacionadas con el siniestro. En caso el ASEGURADO no apruebe la solicitud de prórroga presentada por la COMPAÑÍA, ésta se sujetará al procedimiento establecido para tal efecto en el TUPA de la Superintendencia de Banca, Seguros y AFP’s.", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 3;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("En caso la COMPAÑÍA requiera aclaraciones o precisiones adicionales, respecto a la documentación e información", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 3;
                tableCuerpo.AddCell(cell);


                document.Add(tableCuerpo);

                
                //Pagina 6
                document.NewPage();                
                tableCuerpo = null;
                tableCuerpo = new PdfPTable(columnWidthsCuerpox);
                tableCuerpo.WidthPercentage = 100f;
                tableCuerpo.DefaultCell.UseAscender = true;
                tableCuerpo.DefaultCell.UseDescender = true;
                tableCuerpo.SpacingAfter = 6;
                tableCuerpo.SpacingBefore = 10;


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("presentada, la COMPAÑÍA podrá realizar tal requerimiento dentro de los primeros veinte (20) días de recibida la documentación completa presentada para la solicitud de cobertura, lo que suspenderá el plazo de aprobación o rechazo hasta la presentación de la documentación e información correspondiente.\n\n", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 3;
                tableCuerpo.AddCell(cell);

                
                cell = new PdfPCell(new Phrase("Lugares autorizados por la COMPAÑÍA para solicitar la cobertura del Seguro", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.BackgroundColor = BaseColor.LIGHT_GRAY;
                cell.Padding = 4;
                cell.Colspan = 3;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("En las oficinas del CONTRATANTE o el COMERCIALIZADOR, cuya dirección se encuentra detallada en la parte introductoria de la Solicitud-Certificado.\n\n", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 3;
                tableCuerpo.AddCell(cell);


                cell = new PdfPCell(new Phrase("Medios Habilitados para presentar Consultas o Reclamos", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.BackgroundColor = BaseColor.LIGHT_GRAY;
                cell.Padding = 4;
                cell.Colspan = 3;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("El CONTRATANTE/ASEGURADO/Beneficiarios/Herederos pueden hacer consultas o presentar reclamos por los servicios prestados de forma verbal o escrita, a través de los mecanismos que a continuación se detallan:", font_texto));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 3;
                tableCuerpo.AddCell(cell);



                parrafo = new Paragraph();
                parrafo.Add(new Chunk(" ", font_texto));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("a.", font_texto));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("En forma verbal o por escrito (carta simple) en la oficina principal de la COMPAÑÍA ubicada en Calle Amador Merino Reyna N° 267 Of. 402 – San Isidro. Telf. (51-1) 417-5000(***). Escribiendo a: atencion.seguros@chubb.com o ingresando a nuestro formulario web de Atención de Consultas y Reclamos que se encuentra en la siguiente dirección www.chubb.com/pe opción “Contáctenos” – “Solicitud Electrónica”.", font_texto));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk(" ", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("b.", font_texto));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Llamando a las Ejecutivas de Atención al Cliente al teléfono (51-1) 399-1212 (****).", font_texto));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("En los tres mecanismos señalados, como requisito previo para atender el reclamo, se deberá presentar la siguiente información:", font_texto));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 3;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk(" ", font_texto_bold_9));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);

                parrafo = new Paragraph();
                parrafo.Add(new Chunk("°", font_texto_bold).SetTextRise(-2.5f));
                parrafo.Add(new Chunk("    Nombre completo del usuario reclamante.\n", font_texto));
                parrafo.Add(new Chunk("°", font_texto_bold).SetTextRise(-2.5f));
                parrafo.Add(new Chunk("    Fecha de reclamo.\n", font_texto));
                parrafo.Add(new Chunk("°", font_texto_bold).SetTextRise(-2.5f));
                parrafo.Add(new Chunk("    Motivo de reclamo.\n", font_texto));
                parrafo.Add(new Chunk("°", font_texto_bold).SetTextRise(-2.5f));
                parrafo.Add(new Chunk("    Tipo de Seguro.\n", font_texto));
                parrafo.Add(new Chunk("°", font_texto_bold).SetTextRise(-2.5f));
                parrafo.Add(new Chunk("    Detalle del reclamo.", font_texto));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 3;
                tableCuerpo.AddCell(cell);
                                            


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("El reclamo será atendido en un plazo que no debe exceder los quince (15) días hábiles contados a partir de la fecha de recepción del mismo.\n", font_texto));
                parrafo.Add(new Chunk("(***) Horario de Atención: De lunes a jueves: 9:00 am a 6:00 pm y viernes de 9:00 am a 2:00 pm.\n", font_texto));
                parrafo.Add(new Chunk("(****) Horario de atención: lunes a viernes de 9:00 am a 6:00 pm.\n\n", font_texto));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 3;
                tableCuerpo.AddCell(cell);



                cell = new PdfPCell(new Phrase("Otras Instancias Habilitadas para que el ASEGURADO presente reclamos y/o denuncias", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.BackgroundColor = BaseColor.LIGHT_GRAY;
                cell.Padding = 4;
                cell.Colspan = 3;
                tableCuerpo.AddCell(cell);

                
                parrafo = new Paragraph();
                parrafo.Add(new Chunk("°", font_texto_bold).SetTextRise(-2.5f));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Defensoría del Asegurado:", font_texto).SetUnderline(1, -1.5f));
                parrafo.Add(new Chunk(" Dirección: Calle Amador Merino Reyna 307 Piso 9 San Isidro – Edificio Nacional, Lima; Telefax: 01 421-0614; Web: www.defaseg.com.pe", font_texto));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("°", font_texto_bold).SetTextRise(-2.5f));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Superintendencia de Banca, Seguros y AFP: Plataforma de Atención al Usuario:", font_texto).SetUnderline(1, -1.5f));
                parrafo.Add(new Chunk(" Dirección: Av. Dos de Mayo N° 1475, San Isidro, Lima; Teléfono: (51-1) 200-1930 en Lima o 0-800-10840 (llamada gratuita a nivel nacional); Web: www.sbs.gob.pe", font_texto));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("°", font_texto_bold).SetTextRise(-2.5f));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("INDECOPI:", font_texto).SetUnderline(1, -1.5f));
                parrafo.Add(new Chunk(" Dirección: Calle de la Prosa 104, San Borja, Lima; Teléfono: (51-1) 224 7777; Web: www.indecopi.gob.pe\n\n", font_texto));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);


                cell = new PdfPCell(new Phrase("Importante", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.BackgroundColor = BaseColor.LIGHT_GRAY;
                cell.Padding = 4;
                cell.Colspan = 3;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("1.", font_texto_bold).SetTextRise(-2.5f));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("La información contenida en la presente Solicitud-Certificado es a título parcial, la cual se complementa con la información contenida en las Condiciones Generales y Cláusulas Generales de Contratación Comunes a los Seguros de Vida.", font_texto));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);



                parrafo = new Paragraph();
                parrafo.Add(new Chunk("2.", font_texto_bold).SetTextRise(-2.5f));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("El ASEGURADO tiene derecho a solicitar copia de la Póliza del Seguro colectivo a LA COMPAÑÍA, la cual deberá ser entregada en un plazo máximo de quince (15) días calendario contados desde la recepción de la solicitud presentada por el ASEGURADO.", font_texto));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);



                parrafo = new Paragraph();
                parrafo.Add(new Chunk("3.", font_texto_bold).SetTextRise(-2.5f));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Las comunicaciones cursadas por el CONTRATANTE, ASEGURADO, sus Beneficiarios o Herederos Legales al COMERCIALIZADOR sobre aspectos relacionados con el Seguro contratado, tendrán los mismos efectos que si hubieran sido presentadas a LA COMPAÑÍA.", font_texto));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("4.", font_texto_bold).SetTextRise(-2.5f));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Los pagos efectuados por los contratantes del seguro, o terceros encargados del pago, al COMERCIALIZADOR, se considerarán abonados a LA COMPAÑÍA.", font_texto));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("5.", font_texto_bold).SetTextRise(-2.5f));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("ASEGURADO delega al CONTRATANTE la suscripción del correspondiente seguro de desgravamen grupal, aceptando las modificaciones que el contratante decida realizar en relación con los términos y condiciones de la póliza; así como el cambio de empresa aseguradora que brinde respaldo a la misma.", font_texto));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("6.", font_texto_bold).SetTextRise(-2.5f));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("En caso se realice el pago anticipado total o parcial de la operación crediticia asociada al presente seguro, EL ASEGURADO tiene derecho a solicitar a la COMPAÑÍA, según corresponda, la devolución de la prima no devengada.", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("7.", font_texto_bold).SetTextRise(-2.5f));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Los Comprobante de Pago Electrónicos pueden ser descargados ingresando al portal: www.gosocket.net.", font_texto));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);


                document.Add(tableCuerpo);

                
                //Pagina 7
                document.NewPage();
                tableCuerpo = null;
                tableCuerpo = new PdfPTable(columnWidthsCuerpox);
                tableCuerpo.WidthPercentage = 100f;
                tableCuerpo.DefaultCell.UseAscender = true;
                tableCuerpo.DefaultCell.UseDescender = true;
                tableCuerpo.SpacingAfter = 6;
                tableCuerpo.SpacingBefore = 10;


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("8.", font_texto_bold).SetTextRise(-2.5f));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Para el caso de los Comprobantes de Pago Electrónicos emitidos a adquirientes o usuarios no electrónicos (Personas Naturales que califiquen) según las normas de Emisión Electrónica, estos se consideran otorgados, cuando sean entregados o puestos a disposición mediante una representación impresa. Dichos comprobantes se encuentran a su disposición en las oficinas de la COMPAÑÍA para proceder a su entrega según su requerimiento.", font_texto));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("9.", font_texto_bold).SetTextRise(-2.5f));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("El ASEGURADO/Beneficiarios/Herederos Legales podrán acercarse o remitir comunicación escrita (carta simple) a la oficina principal del Comercializador ubicado en Av. Tudela y Varela 102, San Isidro. Telf. 422-8008 o escribir a su Corredor de Seguros: informes.cafaese@arias.com.pe o llamar al teléfono: (01) 741 0504 o al celular\n+51 960 803 305\n\n", font_texto));
                parrafo.Add(new Chunk("Horario de atención: lunes a viernes de 8:45 am a 5:30 pm y sábados de 9:00 am a 12:30 pm\n", font_texto));
                parrafo.Add(new Chunk("(**) En la medida que LA ASEGURADORA no requiera expresamente la formalidad de copia certificada para la calificación del siniestro, EL ASEGURADO podrá presentar copia simple de la documentación.\n\n", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);


                cell = new PdfPCell(new Phrase("Cargas", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.BackgroundColor = BaseColor.LIGHT_GRAY;
                cell.Padding = 4;
                cell.Colspan = 3;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("1.", font_texto_bold).SetTextRise(-2.5f));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("El presente Producto presenta obligaciones a cargo del usuario cuyo incumplimiento podría afectar el pago de la indemnización o prestaciones a las que se tendrían derecho.", font_texto_bold));                
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("2.", font_texto_bold).SetTextRise(-2.5f));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Dentro de la vigencia del contrato de seguro, el ASEGURADO se encuentra obligado a informar a LA COMPAÑÍA acerca de los hechos o circunstancias que agraven el riesgo asegurado.\n\n", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 2;
                tableCuerpo.AddCell(cell);


                cell = new PdfPCell(new Phrase("Autorización Acceso Historia Clínica", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.BackgroundColor = BaseColor.LIGHT_GRAY;
                cell.Padding = 4;
                cell.Colspan = 3;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("Si bien EL ASEGURADO o en su caso el BENEFICIARIO, es el responsable de proporcionar toda la documentación e información necesarias en caso de solicitud de cobertura, con la suscripción del presente documento, EL ASEGURADO brinda su consentimiento libre, previo, expreso, inequívoco e informado, para que Chubb Seguros Perú S.A y/o la ENTIDAD FINANCIERA que desembolsa el crédito (esta última en su calidad de Beneficiario de la Póliza de Seguro y solo con la finalidad de gestionar la solicitud de cobertura), pueda solicitar a la clínica, centro médico, hospital, o cualquier otro establecimiento que preste servicios en salud, así como a los médicos tratantes, la exhibición y entrega de su historia clínica y cualquier información complementaria que se encuentre en poder de éstos, autorizando desde ya a dichos establecimientos de salud a la entrega de su información.\n\n", font_texto));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 3;
                cell.SetLeading(1.5f, 1);
                tableCuerpo.AddCell(cell);



                cell = new PdfPCell(new Phrase("Solicitud de Cobertura Fraudulenta", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.BackgroundColor = BaseColor.LIGHT_GRAY;
                cell.Padding = 4;
                cell.Colspan = 3;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("El Asegurado / Beneficiario perderá el derecho a ser indemnizado, quedando la COMPAÑÍA relevada de toda responsabilidad, si en cualquier tiempo, cualquier ASEGURADO / BENEFICIARIO, o terceras personas que actúen en su representación, emplean medios o documentos falsos, dolosos o engañosos, con su conocimiento o sin él, para sustentar una solicitud de cobertura o para derivar beneficios del seguro otorgados por la presente póliza.\n En caso exista más de un Asegurado / Beneficiario, la actuación dolosa o engañosa de uno no afectará el derecho de los demás Beneficiarios, salvo que éste actúe debidamente facultado en representación de éstos.\n\n", font_texto_bold));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 3;
                cell.SetLeading(1.5f, 1);
                tableCuerpo.AddCell(cell);



                cell = new PdfPCell(new Phrase("Autorización de Datos Personales", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.BackgroundColor = BaseColor.LIGHT_GRAY;
                cell.Padding = 4;
                cell.Colspan = 3;
                tableCuerpo.AddCell(cell);


                parrafo = new Paragraph();
                parrafo.Add(new Chunk("ASEGURADO otorga su consentimiento libre, previo, informado, expreso e inequívoco para que LA COMPAÑÍA, cuya dirección se detalla en el encabezado de la póliza, incluya todos sus datos personales consignados en el presente docu - mento, según corresponda, en sus sistemas y base de datos y pueda dar tratamiento a dicha información.\n El ASEGURADO acepta expresamente que la COMPAÑÍA comunique sus datos personales a entidades y/o personas para el cumplimiento de las actividades necesarias para el desarrollo del servicio contratado, cuyo listado completo se encuentra en la página web www.chubb.com/pe. Esta autorización incluye compartir información con terceros para fines estadísticos, de siniestralidad y de control de fraudes. LA COMPAÑÍA garantizará la confidencialidad de sus datos, salvo lo indicado en el presente documento.\n", font_texto));
                parrafo.Add(new Chunk("El ASEGURADO acepta y consiente que el tratamiento de los datos personales tendrá como consecuencia que estos puedan ser tratados por LA COMPAÑÍA para realizar estudios estadísticos y de siniestralidad, remitir información sobre sus productos y servicios, a través de medios electrónicos, llamadas telefónicas o correspondencia escrita, así como el flujo transfronterizo de la información a otras entidades ubicadas en Estados Unidos con la finalidad de realizar activida-des relacionadas a la naturaleza del contrato, garantizar la continuidad de las operaciones de la empresa ante cualquier contingencia y la gestión de otras solicitudes o contratos por parte de la COMPAÑÍA.\n Asimismo, EL ASEGURADO acepta que sus datos puedan ser cedidos exclusivamente con las finalidades indicadas ante-riormente a otras personas naturales o jurídicas con las que la ASEGURADORA mantiene o suscribe acuerdos de colabo-ración, cuyo listado completo se encuentra en la página web www.chubb.com/pe, respetando el ", font_texto));
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Padding = 4;
                cell.Colspan = 3;
                cell.SetLeading(1.5f, 1);
                tableCuerpo.AddCell(cell);

                document.Add(tableCuerpo);

                //Pagina 8 -copia 1
                document.NewPage();
                crearPaginaFinal(document, writer,"CLIENTE",credito, facial); 

                //Pagina 8 -copia 2
                document.NewPage();
                crearPaginaFinal(document, writer, "CAFAE-SE", credito, facial); 

                //Pagina 8 -copia 3
                document.NewPage();
                crearPaginaFinal(document, writer, "CORREDORA", credito, facial); 



                document.Close();

            }
            catch (Exception ex)
            {
                if (document != null)
                    document.Close();
            }
            return arrayOutputStream_o;
        }

        private void crearPaginaInicial(Document document, string tipo, CreditoEntity credito)
        {
            Font font_titulo = new Font(FontFactory.GetFont("Verdana", 14).BaseFont, 14, Font.BOLDITALIC);
            Font font_titulo_bold = FontFactory.GetFont("Verdana", 14F, Font.BOLD);
            Font font_texto_11 = FontFactory.GetFont("Verdana", 11F, Font.BOLD);
            Font font_texto = FontFactory.GetFont("Verdana", 10F, Font.NORMAL);
            Font font_texto_bold = FontFactory.GetFont("Verdana", 10F, Font.BOLD);
            Font font_texto_bold_9 = FontFactory.GetFont("Verdana", 9F, Font.BOLD);
            Font font_texto_cursiva = FontFactory.GetFont("italic", 10F, Font.ITALIC);
            Font font_texto_cursiva_9 = FontFactory.GetFont("Helvetica", 9F, Font.ITALIC);
            Font font_texto_firma = FontFactory.GetFont("Helvetica", 7F, Font.NORMAL);
            Font font_texto_firma_negrita = FontFactory.GetFont("Helvetica", 7F, Font.BOLD);
            Font font_texto_9 = FontFactory.GetFont("Helvetica", 9F, Font.NORMAL);
            Font font_texto_8 = FontFactory.GetFont("Verdana", 8F, Font.NORMAL);
            Font font_Datos = FontFactory.GetFont("Helvetica", 9F, Font.NORMAL);
            Font font_Datos_bold = FontFactory.GetFont("Helvetica", 9F, Font.BOLD);
            Font font_Datos_Dir = FontFactory.GetFont("Helvetica", 7F, Font.NORMAL);

            LineDash solid = new SolidLine();
            solid.setLineaWidth(0.8f);

            //float[] columnWidths = { 5f, 3f, 0.3f, 1.5f, 2.2f };
            //PdfPTable table1 = new PdfPTable(columnWidths);
            //table1.WidthPercentage = 100f;
            //table1.DefaultCell.UseAscender = true;
            //table1.DefaultCell.UseDescender = true;

            //string thisApp = HttpContext.Current.Request.PhysicalApplicationPath.ToString();
            //Image img = Image.GetInstance(thisApp + "/img/chubb.png");
            //img.ScaleToFit(130, 28);

            ////1 fila
            //PdfPCell cell = new PdfPCell(img);
            //cell.Border = PdfPCell.NO_BORDER;
            //cell.HorizontalAlignment = Element.ALIGN_LEFT;
            //cell.VerticalAlignment = Element.ALIGN_TOP;
            //cell.Rowspan = 4;
            //table1.AddCell(cell);

            //cell = new PdfPCell(new Phrase("Chubb Seguros Perú S.A.", font_Datos_Dir));
            //cell.Border = PdfPCell.NO_BORDER;
            //cell.HorizontalAlignment = Element.ALIGN_LEFT;
            //cell.VerticalAlignment = Element.ALIGN_MIDDLE;
            //table1.AddCell(cell);

            //cell = new PdfPCell(new Phrase(" ", font_Datos_Dir));
            //cell.Border = PdfPCell.NO_BORDER;
            //cell.HorizontalAlignment = Element.ALIGN_LEFT;
            //cell.VerticalAlignment = Element.ALIGN_MIDDLE;
            //table1.AddCell(cell);

            //cell = new PdfPCell(new Phrase("O (511) 417-5000", font_Datos_Dir));
            //cell.Border = PdfPCell.NO_BORDER;
            //cell.HorizontalAlignment = Element.ALIGN_LEFT;
            //cell.VerticalAlignment = Element.ALIGN_MIDDLE;
            //table1.AddCell(cell);

            //img = Image.GetInstance(thisApp + "/img/cafae-se.png");
            //img.ScaleToFit(150, 25);
            //cell = new PdfPCell(img);
            //cell.Border = PdfPCell.NO_BORDER;
            //cell.HorizontalAlignment = Element.ALIGN_RIGHT;
            //cell.VerticalAlignment = Element.ALIGN_TOP;
            //cell.Rowspan = 4;
            //table1.AddCell(cell);


            ////2 fila  
            //cell = new PdfPCell(new Phrase("Calle Amador Merino Reyna 267, Of.402", font_Datos_Dir));
            //cell.Border = PdfPCell.NO_BORDER;
            //cell.HorizontalAlignment = Element.ALIGN_LEFT;
            //cell.VerticalAlignment = Element.ALIGN_MIDDLE;
            //table1.AddCell(cell);

            //cell = new PdfPCell(new Phrase(" ", font_Datos_Dir));
            //cell.Border = PdfPCell.NO_BORDER;
            //cell.HorizontalAlignment = Element.ALIGN_LEFT;
            //cell.VerticalAlignment = Element.ALIGN_MIDDLE;
            //table1.AddCell(cell);

            //cell = new PdfPCell(new Phrase("www.chubb.com/pe", font_Datos_Dir));
            //cell.Border = PdfPCell.NO_BORDER;
            //cell.HorizontalAlignment = Element.ALIGN_LEFT;
            //cell.VerticalAlignment = Element.ALIGN_MIDDLE;
            //table1.AddCell(cell);


            ////3 fila
            //cell = new PdfPCell(new Phrase("San Isidro – Lima 27", font_Datos_Dir));
            //cell.Border = PdfPCell.NO_BORDER;
            //cell.HorizontalAlignment = Element.ALIGN_LEFT;
            //cell.VerticalAlignment = Element.ALIGN_MIDDLE;
            //table1.AddCell(cell);

            //cell = new PdfPCell(new Phrase(" ", font_Datos_Dir));
            //cell.Border = PdfPCell.NO_BORDER;
            //cell.HorizontalAlignment = Element.ALIGN_LEFT;
            //cell.VerticalAlignment = Element.ALIGN_MIDDLE;
            //table1.AddCell(cell);

            //cell = new PdfPCell(new Phrase(" ", font_Datos_Dir));
            //cell.Border = PdfPCell.NO_BORDER;
            //cell.HorizontalAlignment = Element.ALIGN_LEFT;
            //cell.VerticalAlignment = Element.ALIGN_MIDDLE;
            //table1.AddCell(cell);


            ////4 fila
            //cell = new PdfPCell(new Phrase("Perú", font_Datos_Dir));
            //cell.Border = PdfPCell.NO_BORDER;
            //cell.HorizontalAlignment = Element.ALIGN_LEFT;
            //cell.VerticalAlignment = Element.ALIGN_MIDDLE;
            //table1.AddCell(cell);

            //cell = new PdfPCell(new Phrase(" ", font_Datos_Dir));
            //cell.Border = PdfPCell.NO_BORDER;
            //cell.HorizontalAlignment = Element.ALIGN_LEFT;
            //cell.VerticalAlignment = Element.ALIGN_MIDDLE;
            //table1.AddCell(cell);

            //cell = new PdfPCell(new Phrase(" ", font_Datos_Dir));
            //cell.Border = PdfPCell.NO_BORDER;
            //cell.HorizontalAlignment = Element.ALIGN_LEFT;
            //cell.VerticalAlignment = Element.ALIGN_MIDDLE;
            //table1.AddCell(cell);

            //document.Add(table1);

            Paragraph parrafo = new Paragraph("Seguro de Desgravamen – Soles", font_titulo_bold);
            parrafo.Alignment = Element.ALIGN_JUSTIFIED;
            document.Add(parrafo);

            parrafo = new Paragraph("Solicitud-Certificado N°", font_texto_bold);
            parrafo.Alignment = Element.ALIGN_JUSTIFIED;
            document.Add(parrafo);

            parrafo = new Paragraph("Póliza N°44 – 276916", font_texto_bold);
            parrafo.Alignment = Element.ALIGN_JUSTIFIED;
            document.Add(parrafo);

            parrafo = new Paragraph("Código SBS: VI2037410010. Adecuado a la Ley N° 29946 y sus normas reglamentarias", font_texto_bold);
            parrafo.Alignment = Element.ALIGN_JUSTIFIED;
            document.Add(parrafo);


            float[] columnWidthsDatosSeg = { 5.5f, 0.7f, 3.2f };
            PdfPTable tableDatosSeg = new PdfPTable(columnWidthsDatosSeg);
            tableDatosSeg.WidthPercentage = 100f;
            tableDatosSeg.DefaultCell.UseAscender = true;
            tableDatosSeg.DefaultCell.UseDescender = true;
            tableDatosSeg.SpacingAfter = 6;
            tableDatosSeg.SpacingBefore = 6;

            //1
            PdfPCell cell = new PdfPCell(new Phrase("Compañía de Seguros", font_texto_bold));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.BackgroundColor = BaseColor.LIGHT_GRAY;
            cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            cell.Padding = 4;
            cell.Colspan = 3;            
            tableDatosSeg.AddCell(cell);

            //2
            cell = new PdfPCell(new Phrase("Nombre: Chubb Perú S.A Companía de Seguros y Reaseguros", font_texto));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.Padding = 4;
            cell.CellEvent = new CustomBorder(solid, null, null, null);
            tableDatosSeg.AddCell(cell);

            cell = new PdfPCell(new Phrase(" ", font_texto));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.CellEvent = new CustomBorder(null, null, null, null);
            tableDatosSeg.AddCell(cell);

            cell = new PdfPCell(new Phrase("RUC: 20390625007", font_texto));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.CellEvent = new CustomBorder(null, solid, null, null);
            tableDatosSeg.AddCell(cell);


            //3
            cell = new PdfPCell(new Phrase("Dirección: Calle Amador Merino Reyna 267 Of. 402, San Isidro, Lima", font_texto));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.Padding = 4;
            cell.CellEvent = new CustomBorder(solid, null, null, null);
            tableDatosSeg.AddCell(cell);

            cell = new PdfPCell(new Phrase(" ", font_texto));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.CellEvent = new CustomBorder(null, null, null, null);
            tableDatosSeg.AddCell(cell);

            cell = new PdfPCell(new Phrase("Teléfono: (51-1) 417-5000", font_texto));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.CellEvent = new CustomBorder(null, solid, null, null);
            tableDatosSeg.AddCell(cell);


            //4
            cell = new PdfPCell(new Phrase("Correo Electrónico: atencion.seguros@chubb.com", font_texto));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.Padding = 4;
            cell.CellEvent = new CustomBorder(solid, null, null, solid);
            tableDatosSeg.AddCell(cell);

            cell = new PdfPCell(new Phrase(" ", font_texto));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.CellEvent = new CustomBorder(null, null, null, solid);
            tableDatosSeg.AddCell(cell);

            cell = new PdfPCell(new Phrase("Página web: www.chubb.com/pe", font_texto));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.CellEvent = new CustomBorder(null, solid, null, solid);
            tableDatosSeg.AddCell(cell);

            //5
            cell = new PdfPCell(new Phrase(" ", font_texto));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.Colspan = 3;
            cell.FixedHeight = 3;
            cell.CellEvent = new CustomBorder(null, null, null, null);
            tableDatosSeg.AddCell(cell);


            //6
            cell = new PdfPCell(new Phrase("Datos del Contratante/Comercializador", font_texto_bold));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.BackgroundColor = BaseColor.LIGHT_GRAY;
            cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            cell.Padding = 4;
            cell.Colspan = 3;
            tableDatosSeg.AddCell(cell);

            //7
            cell = new PdfPCell(new Phrase("Nombre Comercial: CAFAE-SE", font_texto));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.Padding = 4;
            cell.CellEvent = new CustomBorder(solid, null, null, null);
            tableDatosSeg.AddCell(cell);

            cell = new PdfPCell(new Phrase(" ", font_texto));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.CellEvent = new CustomBorder(null, null, null, null);
            tableDatosSeg.AddCell(cell);

            cell = new PdfPCell(new Phrase("RUC: 20155611147", font_texto));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.CellEvent = new CustomBorder(null, solid, null, null);
            tableDatosSeg.AddCell(cell);


            //8
            cell = new PdfPCell(new Phrase("Dirección: Av. Francisco Tudela y Varela Nro. 102", font_texto));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.Padding = 4;
            cell.CellEvent = new CustomBorder(solid, null, null, null);
            tableDatosSeg.AddCell(cell);

            cell = new PdfPCell(new Phrase(" ", font_texto));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.CellEvent = new CustomBorder(null, null, null, null);
            tableDatosSeg.AddCell(cell);

            cell = new PdfPCell(new Phrase("Distrito: San Isidro", font_texto));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.CellEvent = new CustomBorder(null, solid, null, null);
            tableDatosSeg.AddCell(cell);


            //9
            cell = new PdfPCell(new Phrase("Provincia: Lima", font_texto));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.Padding = 4;
            cell.CellEvent = new CustomBorder(solid, null, null, null);
            tableDatosSeg.AddCell(cell);

            cell = new PdfPCell(new Phrase(" ", font_texto));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.CellEvent = new CustomBorder(null, null, null, null);
            tableDatosSeg.AddCell(cell);

            cell = new PdfPCell(new Phrase("Departamento: Lima", font_texto));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.CellEvent = new CustomBorder(null, solid, null, null);
            tableDatosSeg.AddCell(cell);

            //10
            cell = new PdfPCell(new Phrase("Teléfono: (01) 422-8008", font_texto));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.Padding = 4;
            cell.CellEvent = new CustomBorder(solid, null, null, solid);
            tableDatosSeg.AddCell(cell);

            cell = new PdfPCell(new Phrase(" ", font_texto));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.CellEvent = new CustomBorder(null, null, null, solid);
            tableDatosSeg.AddCell(cell);

            cell = new PdfPCell(new Phrase("Página web: www.cafae-se.com.pe", font_texto));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.CellEvent = new CustomBorder(null, solid, null, solid);
            tableDatosSeg.AddCell(cell);

            document.Add(tableDatosSeg);


            float[] columnWidthsDatosPer = { 1.5f, 1.7f };
            PdfPTable tableDatosPer = new PdfPTable(columnWidthsDatosPer);
            tableDatosPer.WidthPercentage = 100f;
            tableDatosPer.DefaultCell.UseAscender = true;
            tableDatosPer.DefaultCell.UseDescender = true;
            tableDatosPer.SpacingAfter = 6;

            //1
            cell = new PdfPCell(new Phrase("Tipo de crédito", font_texto_bold));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.BackgroundColor = BaseColor.LIGHT_GRAY;
            cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            cell.Padding = 4;
            cell.Colspan = 2;
            tableDatosPer.AddCell(cell);

            //2
            cell = new PdfPCell(new Phrase("Individual", font_texto_bold));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.CellEvent = new CustomBorder(solid, solid, null, solid);
            cell.Padding = 4;
            cell.Colspan = 2;
            tableDatosPer.AddCell(cell);

            //3
            cell = new PdfPCell(new Phrase(" ", font_texto));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.Colspan = 2;
            cell.FixedHeight = 3;
            cell.CellEvent = new CustomBorder(null, null, null, null);
            tableDatosPer.AddCell(cell);

            //5
            cell = new PdfPCell(new Phrase("Asegurado", font_texto_bold));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.BackgroundColor = BaseColor.LIGHT_GRAY;
            cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
            cell.Padding = 4;
            cell.Colspan = 2;
            tableDatosPer.AddCell(cell);

            //5
            parrafo = new Paragraph();
            parrafo.Add(new Chunk("Nombre completo: ", font_texto_bold_9));
            parrafo.Add(new Chunk(credito.ASOAPENOM, font_texto_8));            
            cell = new PdfPCell(parrafo);
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.CellEvent = new CustomBorder(solid, solid, null, null);
            cell.Padding = 4;
            cell.Colspan = 2;
            tableDatosPer.AddCell(cell);


            //6
            parrafo = new Paragraph();
            parrafo.Add(new Chunk("Teléfono: ", font_texto_bold_9));
            parrafo.Add(new Chunk(credito.ASOTELF1, font_texto_8));
            cell = new PdfPCell(parrafo);
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.CellEvent = new CustomBorder(solid, null, null, null);
            cell.Padding = 4;
            tableDatosPer.AddCell(cell);

            parrafo = new Paragraph();
            parrafo.Add(new Chunk("DNI: ", font_texto_bold_9));
            parrafo.Add(new Chunk(credito.ASODNI, font_texto_8));
            cell = new PdfPCell(parrafo);            
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.CellEvent = new CustomBorder(null, solid, null, null);
            cell.Padding = 4;
            tableDatosPer.AddCell(cell);


            //7
            parrafo = new Paragraph();
            parrafo.Add(new Chunk("Fecha de nacimiento: ", font_texto_bold_9));
            parrafo.Add(new Chunk(credito.ASOFECNAC, font_texto_8));
            cell = new PdfPCell(parrafo);           
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.CellEvent = new CustomBorder(solid, null, null, null);
            cell.Padding = 4;
            tableDatosPer.AddCell(cell);

            if (credito.ASODIR.Length >=110) credito.ASODIR=credito.ASODIR.Substring(0,110);
            parrafo = new Paragraph();
            parrafo.Add(new Chunk("Dirección: ", font_texto_bold_9));
            parrafo.Add(new Chunk(credito.ASODIR, font_texto_8));
            cell = new PdfPCell(parrafo);
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.CellEvent = new CustomBorder(null, solid, null, null);
            cell.Padding = 4;
            tableDatosPer.AddCell(cell);

            //8
            parrafo = new Paragraph();
            parrafo.Add(new Chunk("Correo electrónico: ", font_texto_bold_9));
            parrafo.Add(new Chunk(credito.EMAIL_ASO, font_texto_8));                       
            cell = new PdfPCell(parrafo);
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.CellEvent = new CustomBorder(solid, null, null, solid);
            cell.Padding = 4;
            tableDatosPer.AddCell(cell);

            parrafo = new Paragraph();
            parrafo.Add(new Chunk("Relación con el Contratante: ", font_texto_bold_9));
            parrafo.Add(new Chunk("Prestatario", font_texto_11));
            cell = new PdfPCell(parrafo);
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.CellEvent = new CustomBorder(null, solid, null, solid);
            cell.Padding = 4;
            tableDatosPer.AddCell(cell);

            document.Add(tableDatosPer);


            float[] columnWidthsCuerpo = { 1 };
            PdfPTable tableCuerpo = new PdfPTable(columnWidthsCuerpo);
            tableCuerpo.WidthPercentage = 100f;
            tableCuerpo.DefaultCell.UseAscender = true;
            tableCuerpo.DefaultCell.UseDescender = true;
            tableCuerpo.SpacingAfter = 6;

            //1
            cell = new PdfPCell(new Phrase("Beneficiarios", font_texto_bold));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.BackgroundColor = BaseColor.LIGHT_GRAY;
            cell.Padding = 4;
            tableCuerpo.AddCell(cell);

            parrafo = new Paragraph("El Beneficiario es la entidad financiera que respalda el crédito (EL CONTRATANTE) por el total del valor de la suma asegurada a la fecha de siniestro ", font_texto);
            parrafo.Add(new Chunk("(sin incluir intereses compensatorios ni moratorios, penalidades, comisiones o gastos).", font_texto_bold));

            cell = new PdfPCell(parrafo);
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.Padding = 4;
            tableCuerpo.AddCell(cell);

            cell = new PdfPCell(new Phrase(" ", font_texto_bold));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.Padding = 4;
            cell.FixedHeight = 5;
            tableCuerpo.AddCell(cell);

            cell = new PdfPCell(new Phrase("Edad Máxima de Ingreso y de Permanencia", font_texto_bold));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.BackgroundColor = BaseColor.LIGHT_GRAY;
            cell.Padding = 4;
            tableCuerpo.AddCell(cell);

            parrafo = new Paragraph("Persona natural que sea titular de crédito(s) con el CONTRATANTE y que cumplan con las siguientes condiciones de edad:\n", font_texto);
            parrafo.Add(new Chunk("Edad mínima de ingreso: 18 años.\n", font_texto));
            parrafo.Add(new Chunk("Edad máxima de ingreso: 74 años con 364 días.\n", font_texto));
            parrafo.Add(new Chunk("Edad máxima de permanencia: 79 años con 364 días.\n", font_texto));

            cell = new PdfPCell(parrafo);
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.Padding = 4;
            tableCuerpo.AddCell(cell);

            cell = new PdfPCell(new Phrase(" ", font_texto_bold));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.Padding = 4;
            cell.FixedHeight = 5;
            tableCuerpo.AddCell(cell);

            cell = new PdfPCell(new Phrase("Vigencia del Seguro", font_texto_bold));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.BackgroundColor = BaseColor.LIGHT_GRAY;
            cell.Padding = 4;
            tableCuerpo.AddCell(cell);

            parrafo = new Paragraph("La cobertura del seguro será de vigencia mensual, con renovación automática, iniciando el cómputo de su plazo a ", font_texto);
            parrafo.Add(new Chunk("partir de la fecha en que el crédito ha sido desembolsado al ASEGURADO, hasta como máximo la fecha establecida para la cancelación del crédito en el cronograma inicial del crédito, siempre que la póliza matriz se encuentre vigente. En caso la póliza matriz no se encuentre vigente, la Solicitud-Certificado quedará sin efecto automáticamente.", font_texto_bold));

            cell = new PdfPCell(parrafo);
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.Padding = 4;
            tableCuerpo.AddCell(cell);


            cell = new PdfPCell(new Phrase(" ", font_texto_bold));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.Padding = 4;
            cell.FixedHeight = 5;
            tableCuerpo.AddCell(cell);

            cell = new PdfPCell(new Phrase("Descripción del Interés Asegurable", font_texto_bold));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.BackgroundColor = BaseColor.LIGHT_GRAY;
            cell.Padding = 4;
            tableCuerpo.AddCell(cell);

            parrafo = new Paragraph("Cubrir el fallecimiento y la Invalidez Total y Permanente del ASEGURADO, quien asume un crédito con el CONTRATANTE.", font_texto);

            cell = new PdfPCell(parrafo);
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.Padding = 4;
            tableCuerpo.AddCell(cell);

            cell = new PdfPCell(new Phrase(" ", font_texto_bold));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.Padding = 4;
            cell.FixedHeight = 5;
            tableCuerpo.AddCell(cell);

            cell = new PdfPCell(new Phrase("Coberturas", font_texto_bold));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.BackgroundColor = BaseColor.LIGHT_GRAY;
            cell.Padding = 4;
            tableCuerpo.AddCell(cell);

            parrafo = new Paragraph();
            parrafo.Add(new Chunk("°", font_texto_bold).SetTextRise(-2.5f));
            parrafo.Add(new Chunk(" ", font_texto_bold));
            parrafo.Add(new Chunk("Muerte Natural o Accidental:", font_texto_bold).SetUnderline(1, -1.5f));
            parrafo.Add(new Chunk(" En caso de muerte natural o muerte accidental del ASEGURADO durante la vigencia de la\n  póliza, LA COMPAÑÍA pagará al CONTRATANTE la suma asegurada establecida en el presente documento; siempre\n  que se cumpla lo siguiente:\n", font_texto));
            parrafo.Add(new Chunk("(i)  que la Póliza Matriz contratada se encuentre vigente;\n", font_texto));
            parrafo.Add(new Chunk("(ii) que EL CONTRATANTE hubiera venido declarando los datos del ASEGURADO y que hubiera venido efectuando el\n     pago de la prima a LA COMPAÑÍA,\n", font_texto));
            parrafo.Add(new Chunk("(iii) que la causa del fallecimiento no se encuentre comprendida dentro de las exclusiones de la Póliza, y\n", font_texto));
            parrafo.Add(new Chunk("(iv) que EL ASEGURADO no hubiere superado la edad máxima de permanencia indicada en el presente documento.", font_texto));
            cell = new PdfPCell(parrafo);
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.Padding = 4;
            tableCuerpo.AddCell(cell);

            document.Add(tableCuerpo);


            parrafo = new Paragraph(tipo, font_texto_11);
            parrafo.Alignment = Element.ALIGN_RIGHT;
            document.Add(parrafo);
        }

        private void crearPaginaFinal(Document document, PdfWriter writer, string tipo, CreditoEntity credito, bool facial = false)
        {
            Font font_titulo = new Font(FontFactory.GetFont("Verdana", 14).BaseFont, 14, Font.BOLDITALIC);
            Font font_titulo_bold = FontFactory.GetFont("Verdana", 14F, Font.BOLD);
            Font font_texto_11 = FontFactory.GetFont("Verdana", 11F, Font.BOLD);
            Font font_texto = FontFactory.GetFont("Verdana", 10F, Font.NORMAL);
            Font font_texto_bold = FontFactory.GetFont("Verdana", 10F, Font.BOLD);
            Font font_texto_cursiva = FontFactory.GetFont("italic", 10F, Font.ITALIC);
            Font font_texto_cursiva_9 = FontFactory.GetFont("Helvetica", 9F, Font.ITALIC);
            Font font_texto_firma = FontFactory.GetFont("Helvetica", 7F, Font.NORMAL);
            Font font_texto_firma_negrita = FontFactory.GetFont("Helvetica", 7F, Font.BOLD);
            Font font_texto_9 = FontFactory.GetFont("Helvetica", 9F, Font.NORMAL);
            Font font_texto_bold_9 = FontFactory.GetFont("Helvetica", 9F, Font.BOLD);
            Font font_Datos = FontFactory.GetFont("Helvetica", 9F, Font.NORMAL);
            Font font_Datos_bold = FontFactory.GetFont("Helvetica", 9F, Font.BOLD);
            Font font_Datos_Dir = FontFactory.GetFont("Helvetica", 7F, Font.NORMAL);

            LineDash solid = new SolidLine();
            solid.setLineaWidth(0.8f);

            string sFechaCre = credito.CREFOTORG.ToString();
            string sDia = sFechaCre.Substring(0, 2);
            string sMes = sFechaCre.Substring(3, 2);
            string sAnio = sFechaCre.Substring(6, 4);

            float[] columnWidths = { 1 };
            PdfPTable table1 = new PdfPTable(columnWidths);
            table1.WidthPercentage = 100f;
            table1.DefaultCell.UseAscender = true;
            table1.DefaultCell.UseDescender = true;
            table1.SpacingAfter = 50;
            table1.SpacingBefore = 10;


            Paragraph parrafo = new Paragraph();
            parrafo.Add(new Chunk("cumplimiento de la legislación peruana sobre protección de datos de carácter personal.", font_texto));
            PdfPCell cell = new PdfPCell(parrafo);
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.Padding = 4;
            table1.AddCell(cell);


            cell = new PdfPCell(new Phrase(" "));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.Padding = 4;
            table1.AddCell(cell);

            parrafo = new Paragraph();
            parrafo.Add(new Chunk("\nEl ASEGURADO AUTORIZA:              Sí_________                       No_________                                (marcar con una X)", font_texto_bold));
            cell = new PdfPCell(parrafo);
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.Padding = 4;
            table1.AddCell(cell);

            cell = new PdfPCell(new Phrase(" "));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_LEFT;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.Padding = 4;
            table1.AddCell(cell);
            

            parrafo = new Paragraph();
            parrafo.Add(new Chunk("EL ASEGURADO manifiesta que tiene conocimiento sobre sus derechos de acceso, rectificación, oposición y cancelación de sus datos personales, cuyo carácter es gratuito; bastando para ello enviar un correo consignado nombre y apellidos, tipo y número de documentos de identidad, datos respecto de los cuales busca ejercer sus derechos y medio de contacto; mediante comunicación dirigida a: atencion.seguros@chubb.com.\n", font_texto));
            parrafo.Add(new Chunk("La COMPAÑÍA declara que su Banco de Datos Personales ha sido declarado a la Autoridad Nacional de Protección de Datos Personales, mediante inscripción en el Registro Nacional de Protección de Datos Personales con la denominación CLIENTES y el código RNPDP-PJP N° 4036.", font_texto));
            cell = new PdfPCell(parrafo);
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.Padding = 4;
            cell.Colspan = 2;
            table1.AddCell(cell);


            parrafo = new Paragraph();
            parrafo.Add(new Chunk("Los datos personales proporcionados se conservarán mientras no se solicite su cancelación por el titular de la información o hasta un plazo de 10 años a partir del inicio de la relación contractual, lo que suceda primero.\n\n", font_texto));
            cell = new PdfPCell(parrafo);
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.Padding = 4;
            cell.Colspan = 2;
            cell.SetLeading(1.5f, 1);
            table1.AddCell(cell);


            cell = new PdfPCell(new Phrase("Declaraciones", font_texto_bold));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.BackgroundColor = BaseColor.LIGHT_GRAY;
            cell.Padding = 4;
            cell.Colspan = 3;
            table1.AddCell(cell);

            parrafo = new Paragraph();
            parrafo.Add(new Chunk("El ASEGURADO declara que ha tenido a su disposición de manera previa a la contratación del seguro, las Cláusulas Generales de Contratación Comunes a los Seguros de Vida, las Condiciones Generales, Condiciones Especiales (cláusulas adicionales) del seguro que solicita, accediendo a la página web de la COMPAÑÍA: www.chubb.com/pe, así como a la de la Superintendencia de Banca, Seguros y Administradora Privada de Fondos de Pensiones: www.sbs.gob.pe.", font_texto));
            cell = new PdfPCell(parrafo);
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
            cell.VerticalAlignment = Element.ALIGN_TOP;
            cell.Padding = 4;
            cell.Colspan = 2;
            cell.SetLeading(1.5f, 1);
            table1.AddCell(cell);

            document.Add(table1);


            parrafo = new Paragraph();
            parrafo.Add(new Chunk("Fecha de emisión " + sDia + "/" + sMes + "/" + sAnio, font_texto));

            document.Add(parrafo);


            facial = false;
            if (!facial)
            {
                float[] columnWidthsF = { 5, 0.5f, 5, 0.5f, 2 };
                PdfPTable table = new PdfPTable(columnWidthsF);
                table.WidthPercentage = 100f;
                table.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;
                table.SpacingBefore = 40;
                table.SpacingAfter = 270;

                // IMAGEN
                Image imageX = null;
                if (credito.FIRMA_DIG_CHUBB != null)
                {
                    imageX = Image.GetInstance(credito.FIRMA_DIG_CHUBB);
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

                cell = new PdfPCell(new Phrase(" "));
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(solid, solid, solid, null);
                cell.FixedHeight = 70;
                cell.Rowspan = 2;
                table.AddCell(cell);

                //2
                cell = new PdfPCell(new Phrase(credito.CHUBB_NOMBRE,font_texto_bold_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(null, null, solid, null);
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                table.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("ASEGURADO", font_texto_bold_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(null, null, solid, null);
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                table.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                table.AddCell(cell);



                //3
                cell = new PdfPCell(new Phrase("CHUBB SEGUROS PERÚ S.A.", font_texto_bold_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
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

                cell = new PdfPCell(new Phrase("Huella Digital",font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.CellEvent = new CustomBorder(solid, solid, null, solid);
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
                table_imagen.SpacingAfter = 270;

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

                document.Add(table_imagen);
            }

            parrafo = new Paragraph(tipo, font_texto_11);
            parrafo.Alignment = Element.ALIGN_RIGHT;
            document.Add(parrafo);

            PdfPTable tablepie = new PdfPTable(1);
            float x = document.PageSize.Width - (document.PageSize.Width - 20);
            float y = document.PageSize.Height - (document.PageSize.Height - 20);
            int page = 0;

            tablepie.SetWidths(new float[] { 1f });
            tablepie.SetTotalWidth(new float[] { 1f });


            cell = new PdfPCell(new Phrase(tipo, font_texto_11));
            cell.Border = PdfPCell.NO_BORDER;
            cell.HorizontalAlignment = Element.ALIGN_RIGHT;
            cell.VerticalAlignment = Element.ALIGN_MIDDLE;
            tablepie.AddCell(cell);

            tablepie.WriteSelectedRows(0, -1,100, 300, writer.DirectContent);

        }

    }  
}