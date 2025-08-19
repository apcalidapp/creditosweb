using iTextSharp.text;
using iTextSharp.text.pdf;
using iTextSharp.tool.xml.html.table;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class DocumentoLPDP
    {
        public MemoryStream crearLpdpPdf(CreditoEntity entity, bool firma_digital)
        {
            MemoryStream arrayOutputStream_o = new MemoryStream();
            Document document = new Document(PageSize.A4);
            try
            {
                LineDash solid = new SolidLine();
                solid.setLineaWidth(0.5f);
                document.SetMargins(80, 60, 35, 35);
                PdfWriter writer = PdfWriter.GetInstance(document, arrayOutputStream_o);
                document.Open();

                Font font_titulo = FontFactory.GetFont(BaseFont.HELVETICA, 12F, Font.BOLD);
                Font font_texto = FontFactory.GetFont(BaseFont.HELVETICA, 10F, Font.NORMAL);
                Font font_texto_bold = FontFactory.GetFont(BaseFont.HELVETICA, 10F, Font.BOLD);
                Font font_texto_bold_9 = FontFactory.GetFont(BaseFont.HELVETICA, 9F, Font.BOLD);
                Font font_texto_9 = FontFactory.GetFont(BaseFont.HELVETICA, 9F, Font.NORMAL);
                Font font_texto_bold_8 = FontFactory.GetFont(BaseFont.HELVETICA, 8F, Font.BOLD);
                Font font_texto_8 = FontFactory.GetFont(BaseFont.HELVETICA, 8F, Font.NORMAL);
                Font font_texto_10 = FontFactory.GetFont(BaseFont.HELVETICA, 10F, Font.NORMAL);


                string texto = "";
                string texto2 = "";
                string texto3 = "";
                string texto4 = "";
                string texto5 = "";

                string anio = DateTime.Now.Year.ToString();
                string mes = (DateTime.Now).ToString("MM");
                string dia = DateTime.Now.ToString("dd");

                //pagina 1    

                //logo y fecha
                string thisApp = HttpContext.Current.Request.PhysicalApplicationPath.ToString();
                Image imgLogo = Image.GetInstance(thisApp + "/img/logodm.png");
                imgLogo.ScaleToFit(160, 22);

                Paragraph parrafo = new Paragraph("", font_texto_bold_9);
                parrafo.Alignment = Element.ALIGN_RIGHT;
                //document.Add(parrafo);

                float[] columnWidthsL = { 1, 1 };
                PdfPTable tableL = new PdfPTable(columnWidthsL);
                tableL.WidthPercentage = 100f;
                tableL.DefaultCell.UseAscender = true;
                tableL.DefaultCell.UseDescender = true;
                tableL.SpacingBefore = 30;

                PdfPCell cell = new PdfPCell();
                cell = new PdfPCell(imgLogo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.FixedHeight = 20;
                tableL.AddCell(cell);

                cell = new PdfPCell();
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                tableL.AddCell(cell);
                document.Add(tableL);


                //titulo
                float[] columnWidthsT = { 10f };
                PdfPTable tableT = new PdfPTable(columnWidthsT);
                tableT.WidthPercentage = 100f;
                tableT.DefaultCell.UseAscender = true;
                tableT.DefaultCell.UseDescender = true;
                tableT.SpacingBefore = 25;

                cell = new PdfPCell();
                cell = new PdfPCell(new Phrase("AUTORIZACIÓN PARA EL TRATAMIENTO DE DATOS PERSONALES", font_titulo));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                tableT.AddCell(cell);


                cell = new PdfPCell();
                cell = new PdfPCell(new Phrase("EN DERRAMA MAGISTERIAL", font_titulo));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_CENTER;

                tableT.AddCell(cell);

                document.Add(tableT);


                texto = "La información personal suministrada por nuestros asociados es esencial para brindarles adecuada y " + 
                        "eficientemente los diversos servicios que forman parte del objeto de nuestra institución. En caso de no "+ 
                        "contar con dicha información no sería posible poner dichos servicios a su alcance. Constituye información "+
                        "personal (en adelante \"Datos Personales\") la siguiente información: nombre y apellido, nacionalidad, "+
                        "estado civil, documento de identidad, ocupación, actividad económica, descripción del negocio, nivel de "+
                        "estudios, domicilio, correo electrónico, teléfono, actividades que realiza, ingresos económicos, patrimonio, "+
                        "gastos, deudas, entre otros (incluye datos sensibles), así como medios que lo identifican o que lo hacen "+
                        "identificable tales como: fotografías, videos. grabaciones de audio e incluso huella dactilar "+
                        "(datos biométricos) mediante el presente documento quien lo suscribe otorga su autorización a DERRAMA MAGISTERIAL "+
                        "de acuerdo con los siguientes alcances, respecto a sus Datos Personales:";
                Paragraph parrafo2 = new Paragraph(texto, font_texto_9);
                parrafo2.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo2.SpacingBefore = 25;
                parrafo2.SpacingAfter = 15;
                document.Add(parrafo2);


                texto = "De acuerdo a la Ley N°29733, Ley de Protección de Datos Personales, su Reglamento, aprobado por Decreto Supremo N°003-2013-JUS y las demás disposiciones complementarias, el suscrito OTORGA SU AUTORIZACIÓN libre, previa, expresa e informada para que sus “Datos Personales” sean tratados por DERRAMA MAGISTERIAL por lo que dichos datos pueden ser directamente recopilados, registrados, organizados, almacenados, conservados, elaborados, modificados, bloqueados, suprimidos, extraídos, consultados, utilizados, transferidos o procesados de cualquier otra forma prevista por la normativa aplicable así como a completar y actualizar la mencionada información, tanto en territorio nacional como en cualquier parte del mundo, con el objeto de: a) desarrollar acciones comerciales, estudios de mercado, elaboración de perfiles de compra y evaluaciones financieras; b) la remisión - directa o por intermedio de terceros (por medios físicos,  electrónicos o telefónicos) - de publicidad, información, obsequios, ofertas y/o promociones  (personalizadas o generales)  de productos  y/o servicios   de Derrama Magisterial; y, c) el almacenamiento y tratamiento de sus datos con fines estadísticos y/o históricos.";
                texto2 = "El suscrito reconoce que estarán incluidos dentro de sus “Datos Personales\" toda aquella información, operaciones y referencias a los que DERRAMA MAGISTERIAL pudiera acceder en el curso normal de sus actividades, ya sea por haber sido proporcionados por el suscrito o por terceros o por haber sido desarrollados por la institución, tanto en forma física, oral o electrónica y que pudieran calificar como ''Datos Personales\" conforme a la legislación de la materia. En virtud de lo señalado, el suscrito AUTORIZA expresamente a DERRAMA MAGISTERIAL a incorporar su información a los bancos de dates personales que administra, almacenar, dar tratamiento, procesar y transferir su información a sus agencias, afiliadas y socios estratégicos, conforme a los procedimientos que la institución determine en el marco de sus operaciones habituales.";
                texto3 = "El suscrito declara conocer que DERRAMA MAGISTERIAL está legalmente autorizada para tratar la información que se le entrega sobre su situación personal, financiera y crediticia con la finalidad de ejecutar la relación contractual y/o asociativa. Asimismo, declara conocer que para dar cumplimiento a las obligaciones y/o requerimientos que se generen en virtud de las normas vigentes en el ordenamiento jurídico peruano y/o en normas internacionales que le sean aplicables, incluyendo, pero sin limitarse, a las vinculadas al sistema de prevención de lavado de activos y financiamiento del terrorismo y normas prudenciales. DERRAMA MAGISTERIAL podrá dar tratamiento y eventualmente transferir su información a autoridades y terceros autorizados por ley.";
                texto4 = "El suscrito autoriza a DERRAMA MAGISTERIAL a utilizar su información a efectos de: (i) ofrecerle a través de cualquier medio escrito, verbal, electrónico y/o informático cualquiera de los productos o servicios del activo que la institución brinda, incluyendo, pero sin estar limitado a créditos directos e indirectos y otras líneas de crédito, a sus cuentas individuales; así como cualquier otro producto o servicio de DERRAMA MAGISTERIAL o de los socios estratégicos; y, (ii) transferirla a sus socios estratégicos a efectos de que cada uno de ellos pueda ofrecerle sus productos o servicios, a través de cualquier medio escrito, verbal, electrónico y/o informático.";
                texto5 = "El suscrito declara haber sido informado sobre su derecho a revocar su autorización en cualquier momento así como a ejercer sus derechos de acceso, rectificación, cancelación y oposición siempre que cumpla con los requisitos exigidos por las normas aplicables dirigiéndose a DERRAMA MAGISTERIAL: i) Presencial: en cualquiera de nuestras agencias a nivel nacional en el horario establecido para la atención al público; y/o ii) Virtual: a través del correo electrónico a protecciondatos@derrama.org.pe presentando una solicitud formal.";

                //tabla para las la seccion dividida 
                float[] columnWidthsSeccion = { 0.35f, 10 };
                PdfPTable tableSeccion = new PdfPTable(columnWidthsSeccion);
                tableSeccion.WidthPercentage = 100f;
                tableSeccion.SpacingBefore = 10;
                tableSeccion.SpacingAfter = 10;

                cell = new PdfPCell(new Phrase("1.",font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.SetLeading(0f, 1.5f);
                tableSeccion.AddCell(cell);

                cell = new PdfPCell(new Phrase(texto2, font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.SetLeading(0f, 1.5f);
                tableSeccion.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Colspan = 2;
                tableSeccion.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Colspan = 2;
                tableSeccion.AddCell(cell);

                cell = new PdfPCell(new Phrase("2.", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.SetLeading(0f, 1.5f);
                tableSeccion.AddCell(cell);

                cell = new PdfPCell(new Phrase(texto2, font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.SetLeading(0f, 1.5f);
                tableSeccion.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Colspan = 2;
                tableSeccion.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Colspan = 2;
                tableSeccion.AddCell(cell);

                cell = new PdfPCell(new Phrase("3.", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.SetLeading(0f, 1.5f);
                tableSeccion.AddCell(cell);

                cell = new PdfPCell(new Phrase(texto3, font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.SetLeading(0f, 1.5f);
                tableSeccion.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Colspan = 2;
                tableSeccion.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Colspan = 2;
                tableSeccion.AddCell(cell);

                document.Add(tableSeccion);


                //pagina 2
                //logo y fecha
                document.NewPage();
                thisApp = HttpContext.Current.Request.PhysicalApplicationPath.ToString();
                imgLogo = Image.GetInstance(thisApp + "/img/logodm.png");
                imgLogo.ScaleToFit(160, 22);

                parrafo = new Paragraph("", font_texto_bold_9);
                parrafo.Alignment = Element.ALIGN_RIGHT;
                //document.Add(parrafo);

                tableL = new PdfPTable(columnWidthsL);
                tableL.WidthPercentage = 100f;
                tableL.DefaultCell.UseAscender = true;
                tableL.DefaultCell.UseDescender = true;
                tableL.SpacingBefore = 30;

                cell = new PdfPCell();
                cell = new PdfPCell(imgLogo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.FixedHeight = 20;
                tableL.AddCell(cell);

                cell = new PdfPCell();
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                tableL.AddCell(cell);
                document.Add(tableL);

                //tabla para las la seccion dividida                
                tableSeccion = new PdfPTable(columnWidthsSeccion);
                tableSeccion.WidthPercentage = 100f;
                tableSeccion.DefaultCell.UseAscender = true;
                tableSeccion.DefaultCell.UseDescender = true;
                tableSeccion.SpacingBefore = 30;
                tableSeccion.SpacingAfter = 10;

                cell = new PdfPCell(new Phrase("4.", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.SetLeading(0f, 1.5f);
                tableSeccion.AddCell(cell);

                cell = new PdfPCell(new Phrase(texto4, font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.SetLeading(0f, 1.5f);
                tableSeccion.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Colspan = 2;
                tableSeccion.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Colspan = 2;
                tableSeccion.AddCell(cell);

                cell = new PdfPCell(new Phrase("5.", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.SetLeading(0f, 1.5f);
                tableSeccion.AddCell(cell);

                cell = new PdfPCell(new Phrase(texto5, font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;                
                cell.SetLeading(0f, 1.5f);
                tableSeccion.AddCell(cell);

                document.Add(tableSeccion);

                //tabla para los datos del docente
                float[] columnWidthsDatos = { 3, 3, 3 };
                PdfPTable tableDatos = new PdfPTable(columnWidthsDatos);
                tableDatos.WidthPercentage = 100f;
                tableDatos.DefaultCell.UseAscender = true;
                tableDatos.DefaultCell.UseDescender = true;
                tableDatos.SpacingBefore = 10;
                tableDatos.SpacingAfter = 10;

                cell = new PdfPCell(new Phrase("Apellido Paterno", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                tableDatos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Apellido Materno", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                tableDatos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Nomrbes", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                tableDatos.AddCell(cell);

                cell = new PdfPCell(new Phrase(entity.ASOAPEPAT, font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tableDatos.AddCell(cell);

                cell = new PdfPCell(new Phrase(entity.ASOAPEMAT, font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tableDatos.AddCell(cell);

                cell = new PdfPCell(new Phrase(entity.ASONOMBRES, font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tableDatos.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.Colspan = 3;
                tableDatos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Tipo de Documento", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                tableDatos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Número de Documento", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                tableDatos.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                tableDatos.AddCell(cell);

                cell = new PdfPCell(new Phrase("DNI", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tableDatos.AddCell(cell);

                cell = new PdfPCell(new Phrase(entity.ASODNI, font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tableDatos.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                tableDatos.AddCell(cell);

                document.Add(tableDatos);


                //Firmas
                PdfPTable table_firma = null;
                PdfPTable tableM = null;
                PdfPTable table_final = null;
                if (firma_digital)
                {
                    //Tabla para la Firma electronica 
                    Image image = Image.GetInstance(entity.FOTO);
                    image.ScaleToFit(60, 220);

                    float[] column_widths = { 3.7f, 1.5f };
                    PdfPTable table_imagen = new PdfPTable(column_widths);
                    table_imagen.WidthPercentage = 100f;
                    table_imagen.DefaultCell.UseAscender = true;
                    table_imagen.DefaultCell.UseDescender = true;
                    table_imagen.SpacingBefore = 20;

                    cell = new PdfPCell(new Phrase("FIRMA ELECTRÓNICA", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.BorderWidthLeft = 1f;
                    cell.BorderWidthTop = 1f;
                    table_imagen.AddCell(cell);

                    cell = new PdfPCell(image);
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.BorderWidthRight = 1f;
                    cell.BorderWidthTop = 1f;
                    cell.BorderWidthBottom = 1f;
                    cell.Rowspan = 5;
                    cell.Padding = 2;
                    table_imagen.AddCell(cell);

                    cell = new PdfPCell(new Phrase(ObjectUtil.GetStringOrEmpty(entity.ASOAPEPAT + " " + entity.ASOAPEMAT + " " + entity.ASOAPENOM), font_texto_9));
                    cell.Border = PdfPCell.NO_BORDER;             
                    cell.BorderWidthLeft = 1f;
                    table_imagen.AddCell(cell);

                    cell = new PdfPCell(new Phrase("DNI : " + entity.ASODNI, font_texto_9));
                    cell.Border = PdfPCell.NO_BORDER;               
                    cell.BorderWidthLeft = 1f;
                    table_imagen.AddCell(cell);

                    cell = new PdfPCell(new Phrase(entity.TOKEN, font_texto_9));
                    cell.Border = PdfPCell.NO_BORDER;             
                    cell.BorderWidthLeft = 1f;
                    table_imagen.AddCell(cell);

                    
                    cell = new PdfPCell(new Phrase(entity.FECREG_FIRMA_BIO, font_texto_9));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.BorderWidthLeft = 1f;
                    cell.BorderWidthBottom = 1f;
                    table_imagen.AddCell(cell);                    

                    float[] columnWidths_firma = { 0.6f, 1.3f, 0.2f };
                    table_firma = new PdfPTable(columnWidths_firma);
                    table_firma.WidthPercentage = 100;
                    table_firma.DefaultCell.UseAscender = true;
                    table_firma.DefaultCell.UseDescender = true;
                    table_firma.SpacingAfter = 10;

                    cell = new PdfPCell();
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_CENTER;
                    table_firma.AddCell(cell);

                    cell = new PdfPCell(table_imagen);
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    table_firma.AddCell(cell);

                    cell = new PdfPCell();
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    table_firma.AddCell(cell);

                    cell = new PdfPCell();
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    table_firma.AddCell(cell);

                    cell = new PdfPCell(new Phrase("FIRMA DEL QUE AUTORIZA", font_texto_9));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    cell.FixedHeight = 15;
                    table_firma.AddCell(cell);

                    cell = new PdfPCell();
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    table_firma.AddCell(cell);
                    table_final = table_firma;
                }
                else
                {
                    //tabla para la huella digital
                    float[] columnWidthsH = { 1 };
                    PdfPTable tableH = new PdfPTable(columnWidthsH);
                    tableH.WidthPercentage = 100f;
                    tableH.DefaultCell.UseAscender = true;
                    tableH.DefaultCell.UseDescender = true;
                    tableH.SpacingBefore = 1;


                    //cell.BorderColor = BaseColor.BLACK;
                    cell = new PdfPCell();
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.BorderWidthLeft = 1f;
                    cell.BorderWidthTop = 1f;
                    cell.BorderWidthBottom = 1f;
                    cell.BorderWidthRight = 1f;
                    cell.FixedHeight = 88;
                    tableH.AddCell(cell);

                    //tabla para agregar la firma y huella digital
                    float[] columnWidthsM = { 6F,0.8f,3,0.8f, 2.5f };
                    tableM = new PdfPTable(columnWidthsM);
                    tableM.WidthPercentage = 100;
                    tableM.DefaultCell.UseAscender = true;
                    tableM.DefaultCell.UseDescender = true;
                    tableM.SpacingBefore = 1;
                    tableM.SpacingAfter = 1;

                    cell = new PdfPCell(new Phrase(" ",font_texto_9));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    cell.CellEvent = new CustomBorder(null, null, null, solid);
                    cell.FixedHeight = 90;
                    tableM.AddCell(cell);

                    cell = new PdfPCell(new Phrase(" ", font_texto_9));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    tableM.AddCell(cell);

                    cell = new PdfPCell(new Phrase(dia + " / " + mes + " / " + anio, font_texto_9));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    cell.CellEvent = new CustomBorder(null, null, null, solid);
                    cell.FixedHeight = 90;
                    tableM.AddCell(cell);

                    cell = new PdfPCell(new Phrase(" ", font_texto_9));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    tableM.AddCell(cell);

                    cell = new PdfPCell(tableH);
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_CENTER;
                    cell.FixedHeight = 90;
                    tableM.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Firma del docente idéntica a la del DNI", font_texto_9));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.FixedHeight = 20;
                    tableM.AddCell(cell);

                    cell = new PdfPCell(new Phrase(" ", font_texto_9));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    tableM.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Fecha", font_texto_9));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.FixedHeight = 20;
                    tableM.AddCell(cell);

                    cell = new PdfPCell(new Phrase(" ", font_texto_9));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    tableM.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Huella dactilar", font_texto_9));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.FixedHeight = 20;
                    tableM.AddCell(cell);
                    table_final = tableM;
                }
                

                document.Add(table_final);
                        
                              

                document.Close();

            }
            catch (Exception ex)
            {
                if (document != null)
                    document.Close();
                throw ex;
            }
            try
            {
                PdfReader.unethicalreading = true;
                //PdfReader reader = new PdfReader(arrayOutputStream_o.toByteArray());
                //PdfReader reader = new PdfReader(arrayOutputStream_o.toByteArray());
                //PdfStamper stamper = new PdfStamper(reader, arrayOutputStream_e);
                //stamper.setEncryption(solicitud.getDni().getBytes(), null, PdfWriter.ALLOW_PRINTING, PdfWriter.ENCRYPTION_AES_128 | PdfWriter.DO_NOT_ENCRYPT_METADATA);
                //stamper.close();
                //reader.close();
            }
            catch (Exception ex)
            {
                throw ex;
            }
            return arrayOutputStream_o;
        }
        

        private string getMesNombre(DateTime fecha)
        {

            fecha = DateTime.Now;
            string mes = "";


            switch (fecha.Month)
            {
                case 1:
                    mes = "Enero";
                    break;
                case 2:
                    mes = "Febrero";
                    break;
                case 3:
                    mes = "Marzo";
                    break;
                case 4:
                    mes = "Abril";
                    break;
                case 5:
                    mes = "Mayo";
                    break;
                case 6:
                    mes = "Junio";
                    break;
                case 7:
                    mes = "Julio";
                    break;
                case 8:
                    mes = "Agosto";
                    break;
                case 9:
                    mes = "Septiembre";
                    break;
                case 10:
                    mes = "Octubre";
                    break;
                case 11:
                    mes = "Noviembre";
                    break;
                case 12:
                    mes = "Diciembre";
                    break;
            };

            return mes;

        }

    }
}