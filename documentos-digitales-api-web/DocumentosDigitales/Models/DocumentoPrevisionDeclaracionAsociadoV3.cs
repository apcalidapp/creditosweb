using iTextSharp.text.pdf;
using iTextSharp.text;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class DocumentoPrevisionDeclaracionAsociadoV3
    {

        public MemoryStream crearDeclaracionAsociadoPdf(PrevisionEntity entity, string firma_digital)
        {
            MemoryStream arrayOutputStream_o = new MemoryStream();
            Document document = new Document(PageSize.A4);
            try
            {
                LineDash solid = new SolidLine();
                solid.setLineaWidth(0.5f);
                document.SetMargins(5, 5, 15, 15);
                PdfWriter writer = PdfWriter.GetInstance(document, arrayOutputStream_o);
                // Crear el evento OnEndPage
                PdfPageEventHandler pageEventHandler = new PdfPageEventHandler();
                // Establecer el evento OnEndPage en el escritor de PDF
                writer.PageEvent = pageEventHandler;
                document.Open();

                int R = 11;
                int G = 121;
                int B = 197;


                Font font_titulo = FontFactory.GetFont(BaseFont.HELVETICA, 11F, Font.BOLD, new iTextSharp.text.BaseColor(R, G, B));
                Font font_texto = FontFactory.GetFont(BaseFont.HELVETICA, 9F, Font.NORMAL, new iTextSharp.text.BaseColor(R, G, B));
                Font font_texto8 = FontFactory.GetFont(BaseFont.HELVETICA, 8F, Font.NORMAL, new iTextSharp.text.BaseColor(R, G, B));
                Font font_texto_bold = FontFactory.GetFont(BaseFont.HELVETICA, 10F, Font.BOLD, new iTextSharp.text.BaseColor(R, G, B));
                Font font_texto_bold_9 = FontFactory.GetFont(BaseFont.HELVETICA, 9F, Font.BOLD, new iTextSharp.text.BaseColor(R, G, B));
                Font font_texto_9 = FontFactory.GetFont(BaseFont.HELVETICA, 9F, Font.NORMAL, new iTextSharp.text.BaseColor(R, G, B));
                Font font_texto_bold_8 = FontFactory.GetFont(BaseFont.HELVETICA, 8F, Font.BOLD, new iTextSharp.text.BaseColor(R, G, B));
                Font font_texto_bold_6 = FontFactory.GetFont(BaseFont.HELVETICA, 6F, Font.BOLD, new iTextSharp.text.BaseColor(R, G, B));
                Font font_texto_8 = FontFactory.GetFont(BaseFont.HELVETICA, 8F, Font.NORMAL, new iTextSharp.text.BaseColor(R, G, B));
                Font font_texto_8_underline = FontFactory.GetFont(BaseFont.HELVETICA, 8F, Font.UNDERLINE, new iTextSharp.text.BaseColor(R, G, B));
                Font font_texto_9_white = FontFactory.GetFont(BaseFont.HELVETICA, 9F, Font.NORMAL, BaseColor.WHITE);
                Font font_texto_10 = FontFactory.GetFont(BaseFont.HELVETICA, 10F, Font.NORMAL, new iTextSharp.text.BaseColor(R, G, B));
                Font font_small_bold = FontFactory.GetFont(BaseFont.HELVETICA, 5, Font.BOLD, new iTextSharp.text.BaseColor(R, G, B));


                string texto = "";
                string texto2 = "";
                string texto3 = "";
                string texto4 = "";
                string texto5 = "";
                string texto6 = "";
                string texto7 = "";
                string texto8 = "";
                //pagina 1    

                //logo y fecha
                string thisApp = HttpContext.Current.Request.PhysicalApplicationPath.ToString();
                Image imgLogo = Image.GetInstance(thisApp + "/img/logodm.png");
                imgLogo.ScaleToFit(160, 22);

                string anio = DateTime.Now.Year.ToString();
                string mes = getMesNombre(DateTime.Now);
                string dia = DateTime.Now.ToString("dd");

                Paragraph parrafo = new Paragraph("\n Fecha: " + dia + " de " + mes + " del " + anio, font_texto);
                parrafo.Alignment = Element.ALIGN_RIGHT;
                //document.Add(parrafo);

                float[] columnWidthsL = { 1, 1 };
                PdfPTable tableL = new PdfPTable(columnWidthsL);
                tableL.WidthPercentage = 100f;
                tableL.DefaultCell.UseAscender = true;
                tableL.DefaultCell.UseDescender = true;
                tableL.SpacingBefore = 10;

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


                //titulo
                float[] columnWidthsT = { 10f };
                PdfPTable tableT = new PdfPTable(columnWidthsT);
                tableT.WidthPercentage = 100f;
                tableT.DefaultCell.UseAscender = true;
                tableT.DefaultCell.UseDescender = true;
                tableT.SpacingBefore = 10;

                cell = new PdfPCell();
                cell = new PdfPCell(new Phrase("DECLARACIÓN DE ASOCIADO", font_titulo));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                tableT.AddCell(cell);

                //document.Add(tableT);



                texto = "Mediante la presente, yo ";
                texto += entity.ASOAPEPAT + " " + entity.ASOAPEMAT + " " + entity.ASOAPENOM;
                texto += " identificado(a) con DNI ";
                texto += entity.ASODNI;
                texto += " declaro mi voluntad de asociarme a la Derrama Magisterial (\"Derrama\"), al amparo del artículo 2° incisos";
                texto += " 13, 14, 15 y 24 literal a), el artículo 23°, 24° y demás pertinentes de la Constitución Política del";
                texto += " Perú, y del D.S. N° 021-88-ED que aprueba el Estatuto de la Derrama. La presente voluntad de asociación se sujeta a la condición suspensiva contenida en este documento, de ser aplicable.";
                Paragraph parrafo2 = new Paragraph(texto, font_texto_8);
                parrafo2.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo2.SpacingAfter = 5;
                //document.Add(parrafo2);


                texto = "En virtud a esta voluntad de asociación, declaro mi calidad de asociado de la Derrama, la cual ratifico a través del presente " +
                    "documento, de acuerdo a lo establecido en el artículo 6° del Estatuto, así como también declaro conocer y aceptar las estipulaciones y demás disposiciones " +
                    "contenidas en el Estatuto, a las que me someto íntegramente y, por lo tanto: \n" +
                    "- Me obligo a realizar el pago del aporte mensual de mi calidad de asociado. Dicho aporte generará o incrementará mi Fondo " +
                    "de Retiro Previsional(1) y me otorgará derechos y beneficios solidarios(2)(3), además de permitirme acceder a los servicios " +
                    "que Derrama brinda. La presente declaración se realiza en virtud de lo establecido en la Resolución Ministerial N° " +
                    "561 - 93 - ED, correspondiente al aporte unitario mensual equivalente al 0.5 % de la UIT.\n" +
                    "- Declaro mi voluntad de autorizar el descuento de mis aportes de las remuneraciones que perciba a través de la Planilla Única " +
                    "de Pagos por la Instancia de Gestión Educativa Descentralizada (IGED) del Ministerio de Educación correspondiente, " +
                    "autorización que se mantendrá vigente e inalterable hasta la fecha de mi cese definitivo del magisterio nacional.\n" +
                    "Con este fin, suscribo los documentos necesarios, autorizando expresamente a la Derrama para ejecutar el cobro por " +
                    "concepto de aportes a partir de la fecha de mi asociación, según dispone el D.S.N° 004 - 2007 - ED y D.S.N° 010 - 2014 - EF.";

                Paragraph parrafo3 = new Paragraph(texto, font_texto_8);
                parrafo3.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo3.SpacingAfter = 8;
                //document.Add(parrafo3);


                texto = "En caso mis aportes no puedan ser descontados de la Planilla Única de Pagos, me comprometo a su pago mensual oportuno " +
                    "como asociado a través de los diversos canales de pago de la Derrama (4).\n";

                texto2 = "La presente condición suspensiva solo resultará aplicable para aquellos docentes que, a la fecha de " +
                    "suscripción del presente documento, no cuenten con el nombramiento como docente del Magisterio Nacional.\n";

                texto3 = "Mi voluntad de asociación, en los términos contenidos en el presente documento, se sujeta a la condición suspensiva de mi " +
                    "nombramiento como docente del Magisterio Nacional. En el momento en que dicha condición se materialice, el presente " +
                    "documento surtirá todos sus efectos y la Derrama quedará plenamente autorizada para proceder con el llenado del " +
                    "“Formato N° 01: Autorización de Descuento Mediante la Planilla Única de Pago” (5) de conformidad con el Acuerdo de Llenado " +
                    "que es parte integrante de este documento como Anexo N° 01, cuyo contenido he leído y acepto en su totalidad. El Acuerdo " +
                    "de Llenado tiene por objetivo establecer los términos y condiciones para que la Derrama complete la información " +
                    "necesaria para la plena eficacia de la autorización de descuento y la presente declaración de asociado.";

                Paragraph parrafo3_1 = new Paragraph(texto, font_texto_8);
                parrafo3_1.Add(new Chunk("Condición Suspensiva: ", font_texto_bold_8));
                parrafo3_1.Add(new Chunk(texto2, font_texto_8));
                parrafo3_1.Add(new Chunk(texto3, font_texto_8));
                parrafo3_1.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo3_1.SpacingAfter = 8;
                //document.Add(parrafo3);


                //tabla para las la seccion dividida (parrafo 3 y 3_1)
                float[] columnWidthsSeccion = { 1, 0.05f, 1 };
                PdfPTable tableSeccion = new PdfPTable(columnWidthsSeccion);
                tableSeccion.WidthPercentage = 100f;
                tableSeccion.DefaultCell.UseAscender = true;
                tableSeccion.DefaultCell.UseDescender = true;
                tableSeccion.SpacingBefore = 3;
                tableSeccion.SpacingAfter = 3;

                cell = new PdfPCell(parrafo3);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tableSeccion.AddCell(cell);

                cell = new PdfPCell(new Phrase(""));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                tableSeccion.AddCell(cell);

                cell = new PdfPCell(parrafo3_1);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tableSeccion.AddCell(cell);

                Paragraph parrafo4 = new Paragraph("Asimismo, autorizo el uso de mis datos personales conforme a la Ley N° 29733 Ley de Protección de Datos Personales dentro de los alcances referidos en el presente documento (*)", font_texto_8);
                parrafo4.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo4.SpacingAfter = 5;
                //document.Add(parrafo4);


                //tabla para la casilla de confirmacion
                float[] columnWidthsC = { 1, 1, 1, 1 };
                PdfPTable tableCC = new PdfPTable(columnWidthsC);
                tableCC.DefaultCell.UseAscender = true;
                tableCC.DefaultCell.UseDescender = true;
                tableCC.SpacingBefore = 1;


                if (entity.LPDP != null && entity.LPDP.Equals("S"))
                {
                    cell = new PdfPCell(new Phrase("X", font_texto_bold));
                }
                else
                {
                    cell = new PdfPCell();
                }
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Border = PdfPCell.NO_BORDER;
                cell.BorderColorTop = new BaseColor(R, G, B);
                cell.BorderColorRight = new BaseColor(R, G, B);
                cell.BorderColorBottom = new BaseColor(R, G, B);
                cell.BorderColorLeft = new BaseColor(R, G, B);
                cell.BorderWidthLeft = 1f;
                cell.BorderWidthTop = 1f;
                cell.BorderWidthBottom = 1f;
                cell.BorderWidthRight = 1f;
                cell.FixedHeight = 20;
                tableCC.AddCell(cell);


                cell = new PdfPCell(new Phrase("SI", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                tableCC.AddCell(cell);



                if (entity.LPDP != null && !entity.LPDP.Equals("S"))
                {
                    cell = new PdfPCell(new Phrase("X", font_texto_bold));
                }
                else
                {
                    cell = new PdfPCell();
                }
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.Border = PdfPCell.NO_BORDER;
                cell.BorderColorTop = new BaseColor(R, G, B);
                cell.BorderColorRight = new BaseColor(R, G, B);
                cell.BorderColorBottom = new BaseColor(R, G, B);
                cell.BorderColorLeft = new BaseColor(R, G, B);
                cell.BorderWidthLeft = 1f;
                cell.BorderWidthTop = 1f;
                cell.BorderWidthBottom = 1f;
                cell.BorderWidthRight = 1f;
                cell.FixedHeight = 20;
                tableCC.AddCell(cell);

                cell = new PdfPCell(new Phrase("NO", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                tableCC.AddCell(cell);


                //Firmas
                PdfPTable table_firma = null;
                PdfPTable tableM = null;
                PdfPTable table_final = null;
                if (firma_digital.Equals("SI"))
                {
                    //Tabla para la Firma electronica 
                    Image image = Image.GetInstance(entity.FOTO);
                    image.ScaleToFit(60, 220);

                    float[] column_widths = { 3.7f, 1.5f };
                    PdfPTable table_imagen = new PdfPTable(column_widths);
                    table_imagen.WidthPercentage = 100f;
                    table_imagen.DefaultCell.UseAscender = true;
                    table_imagen.DefaultCell.UseDescender = true;

                    cell = new PdfPCell(new Phrase("FIRMA ELECTRÓNICA", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.BorderColorTop = new BaseColor(R, G, B);
                    cell.BorderColorLeft = new BaseColor(R, G, B);
                    cell.BorderWidthLeft = 1f;
                    cell.BorderWidthTop = 1f;
                    table_imagen.AddCell(cell);

                    cell = new PdfPCell(image);
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.BorderColorTop = new BaseColor(R, G, B);
                    cell.BorderColorRight = new BaseColor(R, G, B);
                    cell.BorderColorBottom = new BaseColor(R, G, B);
                    cell.BorderWidthRight = 1f;
                    cell.BorderWidthTop = 1f;
                    cell.BorderWidthBottom = 1f;
                    cell.Rowspan = 5;
                    cell.Padding = 2;
                    table_imagen.AddCell(cell);

                    cell = new PdfPCell(new Phrase(ObjectUtil.GetStringOrEmpty(entity.ASOAPEPAT + " " + entity.ASOAPEMAT + " " + entity.ASOAPENOM), font_texto_9));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.BorderColorLeft = new BaseColor(R, G, B);
                    cell.BorderWidthLeft = 1f;
                    table_imagen.AddCell(cell);

                    cell = new PdfPCell(new Phrase("DNI : " + entity.ASODNI, font_texto_9));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.BorderColorLeft = new BaseColor(R, G, B);
                    cell.BorderWidthLeft = 1f;
                    table_imagen.AddCell(cell);

                    cell = new PdfPCell(new Phrase(entity.TOKEN, font_texto_9));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.BorderColorLeft = new BaseColor(R, G, B);
                    cell.BorderWidthLeft = 1f;
                    table_imagen.AddCell(cell);


                    cell = new PdfPCell(new Phrase(entity.FECREG_FIRMA_BIO, font_texto_9));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.BorderColorLeft = new BaseColor(R, G, B);
                    cell.BorderColorBottom = new BaseColor(R, G, B);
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
                    if (entity.TIPOFIRMA != null && entity.TIPOFIRMA.Equals("AUDIO"))
                    {
                        float[] column_widths = { 2.2f };
                        PdfPTable table_imagen = new PdfPTable(column_widths);
                        table_imagen.WidthPercentage = 100f;
                        table_imagen.DefaultCell.UseAscender = true;
                        table_imagen.DefaultCell.UseDescender = true;

                        cell = new PdfPCell(new Phrase("FIRMA ELECTRÓNICA", font_texto_bold));
                        cell.Border = PdfPCell.NO_BORDER;
                        //cell.CellEvent = new CustomBorder(solid, null, solid, null);
                        cell.BorderColorTop = new BaseColor(R, G, B);
                        cell.BorderColorRight = new BaseColor(R, G, B);
                        cell.BorderColorLeft = new BaseColor(R, G, B);
                        cell.BorderWidthLeft = 1f;
                        cell.BorderWidthRight = 1f;
                        cell.BorderWidthTop = 1f;
                        table_imagen.AddCell(cell);

                        cell = new PdfPCell(new Phrase("GRABACIÓN DE VOZ", font_texto_bold));
                        cell.Border = PdfPCell.NO_BORDER;
                        //cell.CellEvent = new CustomBorder(solid, null, solid, null);                        
                        cell.BorderColorRight = new BaseColor(R, G, B);
                        cell.BorderColorLeft = new BaseColor(R, G, B);
                        cell.BorderWidthLeft = 1f;
                        cell.BorderWidthRight = 1f;
                        table_imagen.AddCell(cell);

                        cell = new PdfPCell(new Phrase(ObjectUtil.GetStringOrEmpty(entity.ASOAPEPAT + " " + entity.ASOAPEMAT + " " + entity.ASOAPENOM), font_texto_9));
                        cell.Border = PdfPCell.NO_BORDER;
                        //cell.CellEvent = new CustomBorder(solid, null, null, null);                
                        cell.BorderColorRight = new BaseColor(R, G, B);
                        cell.BorderColorLeft = new BaseColor(R, G, B);
                        cell.BorderWidthLeft = 1f;
                        cell.BorderWidthRight = 1f;
                        table_imagen.AddCell(cell);

                        cell = new PdfPCell(new Phrase("DNI: " + entity.ASODNI, font_texto_9));
                        cell.Border = PdfPCell.NO_BORDER;
                        //cell.CellEvent = new CustomBorder(solid, null, null, null);                
                        cell.BorderColorRight = new BaseColor(R, G, B);
                        cell.BorderColorLeft = new BaseColor(R, G, B);
                        cell.BorderWidthLeft = 1f;
                        cell.BorderWidthRight = 1f;
                        table_imagen.AddCell(cell);

                        cell = new PdfPCell(new Phrase("CÓDIGO: " + entity.TOKEN.ToString(), font_texto_9));
                        cell.Border = PdfPCell.NO_BORDER;
                        //cell.CellEvent = new CustomBorder(solid, null, null, null);                
                        cell.BorderColorRight = new BaseColor(R, G, B);
                        cell.BorderColorLeft = new BaseColor(R, G, B);
                        cell.BorderWidthLeft = 1f;
                        cell.BorderWidthRight = 1f;
                        table_imagen.AddCell(cell);

                        cell = new PdfPCell(new Phrase("FECHA: " + entity.FECREG_AUDIO, font_texto_9));
                        cell.Border = PdfPCell.NO_BORDER;
                        //cell.CellEvent = new CustomBorder(solid, null, null, solid);
                        cell.BorderColorRight = new BaseColor(R, G, B);
                        cell.BorderColorLeft = new BaseColor(R, G, B);
                        cell.BorderWidthLeft = 1f;
                        cell.BorderWidthRight = 1f;
                        table_imagen.AddCell(cell);


                        cell = new PdfPCell(new Phrase("DPTO: " + entity.DPTO, font_texto_9));
                        cell.Border = PdfPCell.NO_BORDER;
                        //cell.CellEvent = new CustomBorder(solid, null, null, solid);
                        cell.BorderColorRight = new BaseColor(R, G, B);
                        cell.BorderColorLeft = new BaseColor(R, G, B);
                        cell.BorderColorBottom = new BaseColor(R, G, B);
                        cell.BorderWidthLeft = 1f;
                        cell.BorderWidthRight = 1f;
                        cell.BorderWidthBottom = 1f;
                        table_imagen.AddCell(cell);


                        float[] columnWidths_firma = { 0.6f, 1.3f, 0.4f };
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
                        cell.BorderColorTop = new BaseColor(R, G, B);
                        cell.BorderColorRight = new BaseColor(R, G, B);
                        cell.BorderColorBottom = new BaseColor(R, G, B);
                        cell.BorderColorLeft = new BaseColor(R, G, B);
                        cell.BorderWidthLeft = 1f;
                        cell.BorderWidthTop = 1f;
                        cell.BorderWidthBottom = 1f;
                        cell.BorderWidthRight = 1f;
                        cell.FixedHeight = 88;
                        tableH.AddCell(cell);

                        //tabla para agregar la firma y huella digital
                        float[] columnWidthsM = { 15F, 4 };
                        tableM = new PdfPTable(columnWidthsM);
                        tableM.WidthPercentage = 80;
                        tableM.DefaultCell.UseAscender = true;
                        tableM.DefaultCell.UseDescender = true;
                        tableM.SpacingBefore = 1;
                        tableM.SpacingAfter = 1;

                        cell = new PdfPCell(new Phrase(".........................................................................", font_texto_9));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                        cell.FixedHeight = 90;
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

                        cell = new PdfPCell(new Phrase("Huella dactilar", font_texto_9_white));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell.VerticalAlignment = Element.ALIGN_TOP;
                        cell.FixedHeight = 20;
                        tableM.AddCell(cell);
                        table_final = tableM;
                    }
                }

                //tabla para las casillas y la firma
                float[] columnWidthsx = { 3, 9 };
                PdfPTable tablex = new PdfPTable(columnWidthsx);
                tablex.WidthPercentage = 100f;
                tablex.DefaultCell.UseAscender = true;
                tablex.DefaultCell.UseDescender = true;
                tablex.SpacingBefore = 10;
                tablex.SpacingAfter = 1;


                cell = new PdfPCell(tableCC);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                tablex.AddCell(cell);

                cell = new PdfPCell(table_final);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                tablex.AddCell(cell);

                //document.Add(tablex);               

                Paragraph parrafo4_1 = new Paragraph("Atentamente,", font_texto8);
                parrafo4_1.Alignment = Element.ALIGN_JUSTIFIED;
                //parrafo4_1.SpacingAfter = 1;

                Paragraph parrafo4_2 = new Paragraph(new Chunk("(X)", font_texto8));
                parrafo4_2.Add(new Paragraph(" Autorizo el uso de mi firma electrónica para el presente documento y formato N° 01: Autorización de Descuento mediante planilla Única de Pago.", font_texto8));
                parrafo4_2.Alignment = Element.ALIGN_JUSTIFIED;


                Paragraph parrafo001 = new Paragraph("Dirección domiciliaria: " + entity.ASODIR, font_texto_8);
                parrafo001.SpacingAfter = 2;
                //document.Add(parrafo001);

                Paragraph parrafo002 = new Paragraph("Dpto./Prov./Dist.: " + entity.DPTO + "/ " + entity.PROVINCIA + "/ " + entity.DISTRITO + "                Referencia: " + entity.DESREFVIV, font_texto_8);
                parrafo002.SpacingAfter = 2;
                //document.Add(parrafo002);

                Paragraph parrafo003 = new Paragraph("Teléfono Fijo:                    Celular: " + entity.CELULAR + "     Email: " + entity.CORREO, font_texto_8);
                parrafo003.SpacingAfter = 2;
                //document.Add(parrafo003);

                Paragraph parrafo004 = new Paragraph("");
                parrafo004.SpacingAfter = 2;
                document.Add(parrafo004);


                texto = " Compuesto por los aportes realizados durante los años de servicio, contabilizados en la Cuenta " +
                        "Individual (**), así como las";

                texto8 =".Para efectos del reconocimiento " +
                        "de rentabilidad, el docente asociado tiene el deber de realizar los aportes mensuales, caso contrario, de no efectuarse los " +
                        "aportes dentro de un periodo determinado, no genera rentabilidad bajo los procedimientos y disposiciones vigentes. " +
                        "Base normativa: Artículo 8° Estatuto DM.\n \n";
                texto2 = " Compuesto por los aportes contabilizados en la Cuenta Individual (**), " +
                        "más un monto adicional asignado por la Derrama, el cual es calculado con el valor de la UIT (Unidad Impositiva" +
                        "Tributaria) vigente a la fecha del cese.\n \n";
                texto7 = " Compuesto por los aportes contabilizados en la " +
                        "Cuenta Individual (**) más un monto adicional hasta alcanzar cuatro (4) " +
                        "Unidades Impositivas Tributarias vigentes a la fecha del incidente.\n";
                texto3 = " El docente asociado podrá suscribir su Carta de Designación de Beneficiarios y renovarla cuantas veces sea necesario, de " +
                         "conformidad al Artículo 7° del Estatuto de la Derrama.\n \n";
                texto4 = " Canales de pago de aportes de DM: En las ventanillas de las oficinas desconcentradas de Derrama y otras entidades " +
                         "financieras o bancarias.\n \n";
                texto5 = " El “Formato 01: Autorización de Descuento Mediante la Planilla Única de Pago” es de uso obligatorio de acuerdo con " +
                        "el Oficio Múltiple N°030 - 2017 - MINEDU / VMGP - DIGEDD - DITEN.\n \n";
                texto6 = " Cuenta Individual: Se denomina “Cuenta Individual” a la metodología empleada sobre el historial de aportes " +
                        "realizados por el asociado para efecto de la contabilidad de aportes y el cálculo de los beneficios previsionales que le " +
                        "corresponderán y que serán otorgados por la Derrama.\n";
                Paragraph parrafo7 = new Paragraph(new Chunk("(1)", font_texto_bold_6).SetTextRise(2f));
                parrafo7.Add(new Chunk("Beneficio por Retiro.", font_texto_bold_8));
                parrafo7.Add(new Chunk(texto, font_texto_8));
                parrafo7.Add (new Chunk(" bonificaciones mensuales y los bonus otorgados por la Derrama", font_texto_bold_8));
                parrafo7.Add(new Chunk(texto8, font_texto_8));
                parrafo7.Add(new Chunk("(2)", font_texto_bold_6).SetTextRise(2f));
                parrafo7.Add(new Chunk("Beneficios por Fallecimiento.", font_texto_bold_8));                
                parrafo7.Add(new Chunk(texto2, font_texto_8));
                parrafo7.Add(new Chunk("Beneficios por Invalidez.", font_texto_bold_8));
                parrafo7.Add(new Chunk(texto7, font_texto_8));
                parrafo7.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo7.SpacingAfter = 5;
                //document.Add(parrafo7); 

                Paragraph parrafo8 = new Paragraph(new Chunk("(3)", font_texto_bold_6).SetTextRise(2f));
                parrafo8.Add(new Chunk(texto3, font_texto_8));
                parrafo8.Add(new Chunk("(4)", font_texto_bold_6).SetTextRise(2f));
                parrafo8.Add(new Chunk(texto4, font_texto_8));
                parrafo8.Add(new Chunk("(5)", font_texto_bold_6).SetTextRise(2f));
                parrafo8.Add(new Chunk(texto5, font_texto_8));
                parrafo8.Add(new Chunk("(**)", font_texto_bold_6).SetTextRise(2f));
                parrafo8.Add(new Chunk(texto6, font_texto_8));
                parrafo8.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo8.SpacingAfter = 5;


                //tabla para las la seccion dividida (parrafo 7)
                PdfPTable tableSeccionPie = new PdfPTable(columnWidthsSeccion);
                tableSeccionPie.WidthPercentage = 100f;
                tableSeccionPie.DefaultCell.UseAscender = true;
                tableSeccionPie.DefaultCell.UseDescender = true;
                tableSeccionPie.SpacingBefore = 5;
                tableSeccionPie.SpacingAfter = 5;

                cell = new PdfPCell(parrafo7);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tableSeccionPie.AddCell(cell);

                cell = new PdfPCell(new Phrase(""));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                tableSeccionPie.AddCell(cell);

                cell = new PdfPCell(parrafo8);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tableSeccionPie.AddCell(cell);



                Paragraph parrafo9 = new Paragraph("USO DE DATOS PERSONALES", font_texto);
                parrafo9.Alignment = Element.ALIGN_JUSTIFIED;
                //parrafo.SpacingAfter = 10;


                texto2 = " (*) A través del presente, otorgo mi consentimiento previo, expreso, inequívoco, explícito e informado para el tratamiento de mis " +
                        "datos personales a Derrama con dirección en Av. Gregorio Escobedo N.° 598, distrito de Jesús María, provincia y departamento " +
                        "de Lima, Perú, para que pueda dar tratamiento a mis datos personales los cuales serán contenidos el Banco de Datos " +
                        "denominado “BASE DE DATOS DOCENTES” con código de registro RNPDP - PJP N.º 9922 con la finalidad de acceder y recibir " +
                        "los programas sociales tipificados en el Estatuto de la Derrama.Declaro conocer que de no prestar mi consentimiento no podré " +
                        "acceder o contratar los servicios prestados por Derrama y declaro conocer que mis datos serán tratados de forma indefinida " +
                        "pudiendo en todo momento revocar mi consentimiento. Tomo conocimiento de que podré ejercer los derechos de acceso, " +
                        "rectificación, cancelación y oposición(derechos ARCO) respecto al tratamiento de mis datos; así como los demás derechos " +
                        "conferidos por la Ley de Protección de Datos Personales – Ley N° 29733 y su Reglamento mediante una solicitud escrita que " +
                        "podré dirigir a la siguiente dirección electrónica: protecciondatos@derrama.org.pe.";
                Paragraph parrafo10 = new Paragraph(texto2, font_texto_8);
                parrafo10.Alignment = Element.ALIGN_JUSTIFIED;
                //parrafo.SpacingAfter = 10;



                ////tabla 2////
                float[] columnWidths2 = { 0.4f, 12, 0.4f };
                PdfPTable table2 = new PdfPTable(columnWidths2);
                table2.WidthPercentage = 100f;
                table2.DefaultCell.UseAscender = true;
                table2.DefaultCell.UseDescender = true;

                //fila 1
                PdfPCell cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                table2.AddCell(cell2);

                cell2 = new PdfPCell(tableL);
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_LEFT;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.PaddingLeft = 10;
                cell2.PaddingRight = 10;
                cell2.FixedHeight = 35;
                table2.AddCell(cell2);

                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                table2.AddCell(cell2);


                //fila 2
                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                table2.AddCell(cell2);

                cell2 = new PdfPCell(tableT);
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.PaddingLeft = 10;
                cell2.PaddingRight = 10;
                cell2.FixedHeight = 35;
                table2.AddCell(cell2);

                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                table2.AddCell(cell2);


                //fila 3
                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                table2.AddCell(cell2);

                cell2 = new PdfPCell(parrafo2);
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell2.PaddingLeft = 3;
                cell2.PaddingRight = 3;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                table2.AddCell(cell2);

                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                table2.AddCell(cell2);


                //fila 4
                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                table2.AddCell(cell2);

                cell2 = new PdfPCell(tableSeccion);
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.PaddingLeft = 3;
                cell2.PaddingRight = 3;
                table2.AddCell(cell2);

                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                table2.AddCell(cell2);


                //fila 5
                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                table2.AddCell(cell2);

                cell2 = new PdfPCell(parrafo4);
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.PaddingLeft = 3;
                cell2.PaddingRight = 3;
                cell2.FixedHeight = 20;
                table2.AddCell(cell2);

                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                table2.AddCell(cell2);


                //fila 6
                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                table2.AddCell(cell2);

                cell2 = new PdfPCell(tablex);
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.PaddingLeft = 3;
                cell2.PaddingRight = 3;
                table2.AddCell(cell2);

                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                table2.AddCell(cell2);


                //fila 8
                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                table2.AddCell(cell2);

                cell2 = new PdfPCell(parrafo4_1);
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_LEFT;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.PaddingLeft = 3;
                cell2.PaddingRight = 3;
                cell2.FixedHeight = 20;
                table2.AddCell(cell2);

                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                table2.AddCell(cell2);

                //fila 9 
                if (firma_digital.Equals("SI"))
                {
                    cell2 = new PdfPCell();
                    cell2.Border = PdfPCell.NO_BORDER;
                    cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell2.VerticalAlignment = Element.ALIGN_CENTER;
                    table2.AddCell(cell2);

                    cell2 = new PdfPCell(parrafo4_2);
                    cell2.Border = PdfPCell.NO_BORDER;
                    cell2.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell2.VerticalAlignment = Element.ALIGN_CENTER;
                    cell2.PaddingLeft = 10;
                    cell2.PaddingRight = 10;
                    cell2.FixedHeight = 20;//22
                    table2.AddCell(cell2);

                    cell2 = new PdfPCell();
                    cell2.Border = PdfPCell.NO_BORDER;
                    cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell2.VerticalAlignment = Element.ALIGN_CENTER;
                    table2.AddCell(cell2);
                }

                //fila 10
                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                table2.AddCell(cell2);

                cell2 = new PdfPCell(parrafo001);
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_LEFT;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.PaddingLeft = 3;
                cell2.PaddingRight = 3;
                table2.AddCell(cell2);

                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                table2.AddCell(cell2);

                //fila 11
                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                table2.AddCell(cell2);

                cell2 = new PdfPCell(parrafo002);
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_LEFT;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.PaddingLeft = 3;
                cell2.PaddingRight = 3;
                table2.AddCell(cell2);

                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                table2.AddCell(cell2);

                //fila 12
                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                table2.AddCell(cell2);

                cell2 = new PdfPCell(parrafo003);
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_LEFT;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.PaddingLeft = 3;
                cell2.PaddingRight = 3;
                table2.AddCell(cell2);

                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                table2.AddCell(cell2);

                //fila 13
                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                table2.AddCell(cell2);

                cell2 = new PdfPCell(parrafo004);
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_LEFT;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.PaddingLeft = 3;
                cell2.PaddingRight = 3;
                table2.AddCell(cell2);

                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                table2.AddCell(cell2);


                //fila 15
                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                table2.AddCell(cell2);

                cell2 = new PdfPCell(tableSeccionPie);
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.PaddingLeft = 3;
                cell2.PaddingRight = 3;
                table2.AddCell(cell2);

                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                table2.AddCell(cell2);


                //fila 17
                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                table2.AddCell(cell2);

                cell2 = new PdfPCell(parrafo9);
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_LEFT;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.PaddingLeft = 3;
                cell2.PaddingRight = 3;
                table2.AddCell(cell2);

                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                table2.AddCell(cell2);

                //fila 18
                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                table2.AddCell(cell2);

                cell2 = new PdfPCell(parrafo10);
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.PaddingLeft = 3;
                cell2.PaddingRight = 3;
                table2.AddCell(cell2);

                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                table2.AddCell(cell2);


                document.Add(table2);


                document.NewPage();

                //logo y fecha    
                float[] columnWidthsL_2 = { 1 };
                PdfPTable tableL_2 = new PdfPTable(columnWidthsL_2);
                tableL_2.WidthPercentage = 100f;
                tableL_2.DefaultCell.UseAscender = true;
                tableL_2.DefaultCell.UseDescender = true;
                tableL_2.SpacingBefore = 10;

                cell = new PdfPCell();
                cell = new PdfPCell(imgLogo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                cell.FixedHeight = 20;
                tableL_2.AddCell(cell);

                Paragraph parrafo11 = new Paragraph("ACUERDO DE LLENADO - ANEXO N° 01\n", font_titulo);
                parrafo11.Add(new Chunk(" (Solo aplicable a aquellos que no cuenten con nombramiento como docentes del Magisterio Nacional).", font_texto_8));
                parrafo11.Alignment = Element.ALIGN_CENTER;
                parrafo11.SpacingAfter = 50;
                //document.Add(parrafo11);

                texto = "Por medio del presente acuerdo, por un lado, el docente cuyos datos de identificación aparecen en la introducción de la " +
                        "Declaración de Asociado (en adelante, el “Docente”); y, por otro lado, la Derrama Magisterial (en adelante, la “Derrama”), " +
                        "conjuntamente denominados como “Partes”, aceptan como vinculantes los siguientes términos y condiciones:";
                Paragraph parrafo12 = new Paragraph(texto, font_texto_8);
                parrafo12.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo12.SpacingBefore = 20;
                //document.Add(parrafo12);

                texto = "Antecedentes: El Docente aún no ha sido nombrado formalmente como profesor del Magisterio Nacional, siendo que " +
                        "este nombramiento es un evento que se espera ocurra a futuro, por lo que su incorporación como asociado de la " +
                        "Derrama se encuentra sujeta a la condición de que efectivamente se formalice su nombramiento.De esta manera, el " +
                        "Docente suscribe anticipadamente el Formato N° 01: Autorización de Descuento Mediante la Planilla Única de Pago ” " +
                        "(en adelante, “Formato 01”) en la misma fecha que suscribe la Declaración de Asociado (sujeta a condición suspensiva).";

                float[] columnWidthsNumero = { 0.2f, 0.05f, 6 };
                PdfPTable tableNumero = new PdfPTable(columnWidthsNumero);
                tableNumero.WidthPercentage = 100f;
                tableNumero.DefaultCell.UseAscender = true;
                tableNumero.DefaultCell.UseDescender = true;
                tableNumero.SpacingBefore = 5;

                cell = new PdfPCell(new Phrase("I.", font_texto_bold_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tableNumero.AddCell(cell);

                cell = new PdfPCell(new Phrase(""));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                tableNumero.AddCell(cell);

                cell = new PdfPCell(new Phrase(texto, font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tableNumero.AddCell(cell);


                texto = "Considerando que el nombramiento es un evento futuro, existen campos del Formato 01 que no pueden ser llenados a la " +
                        "fecha de su firma, pero que podrán ser completados una vez ocurrido el nombramiento, por lo que las partes consideran " +
                        "conveniente suscribir el presente Acuerdo de Llenado.";
                Paragraph parrafo13 = new Paragraph(texto, font_texto_8);
                parrafo13.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo13.SpacingBefore = 5;
                //document.Add(parrafo12);


                texto2 = "Objetivo: El Docente y la Derrama, de común acuerdo, establecen los términos y condiciones para el llenado de la " +
                        "información que requiere ser completada en el Formato 01, una vez que se cumpla la condición suspensiva de que el " +
                        "Docente sea nombrado como profesor del Magisterio Nacional.";

                float[] columnWidthsNumero2 = { 0.2f, 0.05f, 6 };
                PdfPTable tableNumero2 = new PdfPTable(columnWidthsNumero2);
                tableNumero2.WidthPercentage = 100f;
                tableNumero2.DefaultCell.UseAscender = true;
                tableNumero2.DefaultCell.UseDescender = true;
                tableNumero2.SpacingBefore = 5;

                cell = new PdfPCell(new Phrase("II.", font_texto_bold_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tableNumero2.AddCell(cell);

                cell = new PdfPCell(new Phrase(""));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                tableNumero2.AddCell(cell);

                cell = new PdfPCell(new Phrase(texto2, font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tableNumero2.AddCell(cell);


                texto3 = "Autorización expresa: el Docente autoriza expresamente a la Derrama para que pueda completar la información " +
                        "faltante en todos los campos dejados en blanco en el Formato 01 y gestionar lo necesario para ejecutar el cobro por " +
                        "concepto de aportes, siempre que se cumpla con lo estipulado en el presente acuerdo.";

                float[] columnWidthsNumero3 = { 0.2f, 0.05f, 6 };
                PdfPTable tableNumero3 = new PdfPTable(columnWidthsNumero3);
                tableNumero3.WidthPercentage = 100f;
                tableNumero3.DefaultCell.UseAscender = true;
                tableNumero3.DefaultCell.UseDescender = true;
                tableNumero3.SpacingBefore = 5;

                cell = new PdfPCell(new Phrase("III.", font_texto_bold_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tableNumero3.AddCell(cell);

                cell = new PdfPCell(new Phrase(""));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                tableNumero3.AddCell(cell);

                cell = new PdfPCell(new Phrase(texto3, font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tableNumero3.AddCell(cell);


                texto4 = "Información mínima: Para que la Derrama se encuentre autorizada a llenar la información faltante en el Formato 01, como mínimo, el Docente debe:\n" +
                        "- Completar nombre completos y números de documento nacional de identidad (DNI).\n" +
                        "- Firmar el Formato 01.\n" +
                        "- Dejar su huella en el Formato 01.\n\n" +
                        "Salvo la Información mínima, todos los demás campos podrán ser completados por la Derrama.";

                float[] columnWidthsNumero4 = { 0.2f, 0.05f, 6 };
                PdfPTable tableNumero4 = new PdfPTable(columnWidthsNumero4);
                tableNumero4.WidthPercentage = 100f;
                tableNumero4.DefaultCell.UseAscender = true;
                tableNumero4.DefaultCell.UseDescender = true;
                tableNumero4.SpacingBefore = 5;

                cell = new PdfPCell(new Phrase("IV.", font_texto_bold_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tableNumero4.AddCell(cell);

                cell = new PdfPCell(new Phrase(""));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                tableNumero4.AddCell(cell);

                cell = new PdfPCell(new Phrase(texto4, font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tableNumero4.AddCell(cell);


                texto5 = "Llenado de la información faltante: para completar los campos en blanco del Formato 01 que deban ser llenados, la Derrama deberá seguir necesariamente las instrucciones que se establecen en subrayado a continuación:\n" +
                        "- Punto 1 del Formato 01:\n";
                Paragraph parrafo14 = new Paragraph(texto5, font_texto_8);
                parrafo14.Add(new Chunk("  IGED (DRE/UGEL): ", font_texto_8));
                parrafo14.Add(new Chunk(" Completar con la información de la UGEL o DRE que sea asignada al Docente.\n", font_texto_8_underline));
                parrafo14.Add(new Chunk("- Punto 3 del Formato 01:", font_texto_8));
                parrafo14.Add(new Chunk("Mes y Año: ", font_texto_8));
                parrafo14.Add(new Chunk(" Completar con el mes y año que corresponda a la prestación del servicio de docente.\n", font_texto_8_underline));
                parrafo14.Add(new Chunk("- Lugar y fecha: ", font_texto_8));
                parrafo14.Add(new Chunk(" El Lugar que corresponda y la fecha de la formalización del nombramiento (o posterior).", font_texto_8_underline));


                float[] columnWidthsNumero5 = { 0.2f, 0.05f, 6 };
                PdfPTable tableNumero5 = new PdfPTable(columnWidthsNumero5);
                tableNumero5.WidthPercentage = 100f;
                tableNumero5.DefaultCell.UseAscender = true;
                tableNumero5.DefaultCell.UseDescender = true;
                tableNumero5.SpacingBefore = 5;
                tableNumero5.SpacingAfter = 10;

                cell = new PdfPCell(new Phrase("V.", font_texto_bold_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tableNumero5.AddCell(cell);

                cell = new PdfPCell(new Phrase(""));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                tableNumero5.AddCell(cell);

                cell = new PdfPCell(new Phrase(parrafo14));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tableNumero5.AddCell(cell);


                texto = "Declaraciones de las partes: las partes conjuntamente dejan constancia expresa de que conocen y que están de acuerdo con lo siguiente:";
                Paragraph parrafo15 = new Paragraph(texto, font_texto_8);
                parrafo15.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo15.SpacingBefore = 20;
                //document.Add(parrafo12);

                texto6 = "- Es objetivo común de las partes no requerir ninguna firma o aceptación futura del Formato 01 luego de que sea completado por la\n  Derrama para que dicha autorización despliegue plenos efectos.\n\n" +
                        "- El Docente ha leído íntegramente el Formato 01, conociendo todos los campos que serán llenados por la Derrama.\n\n" +
                        "- No se podrán hacer anotaciones marginales que añadan información a los campos predeterminados en el Formato y en caso sean\n  incorporadas se entenderán como no puestas.\n\n" +
                        "- El Acuerdo constituye el entendimiento completo entre las partes referente a los asuntos de la referencia y reemplaza cualquier otro\n  entendimiento con relación al asunto materia de este Acuerdo de Llenado.\n\n" +
                        "- El Formato 01 contiene espacios que han sido pre redactados (mecanografiados) antes de la firma del Docente, tal como la selección\n  de la condición laboral, los datos de la entidad con quien se asume el compromiso (datos de la " +
                        "Derrama), el detalle del aporte mensual,\n  fijado en 0.5 % de la UIT vigente y la selección de la opción “Aportes  obligatorios mensuales (sindicales, socios cooperativos,\n  asociaciones, etc.)”.";

                float[] columnWidthsNumero6 = { 0.2f, 0.05f, 6 };
                PdfPTable tableNumero6 = new PdfPTable(columnWidthsNumero6);
                tableNumero6.WidthPercentage = 100f;
                tableNumero6.DefaultCell.UseAscender = true;
                tableNumero6.DefaultCell.UseDescender = true;
                tableNumero6.SpacingBefore = 10;
                tableNumero6.SpacingAfter = 200;

                cell = new PdfPCell(new Phrase("", font_texto_bold_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tableNumero6.AddCell(cell);

                cell = new PdfPCell(new Phrase(""));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                tableNumero6.AddCell(cell);

                cell = new PdfPCell(new Phrase(texto6, font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                tableNumero6.AddCell(cell);


                //tabla de firmas
                float[] columnWidthsF = { 1, 0.1f, 1 };
                PdfPTable tableF = new PdfPTable(columnWidthsF);
                tableF.WidthPercentage = 110;
                tableF.DefaultCell.UseAscender = true;
                tableF.DefaultCell.UseDescender = true;
                tableF.SpacingBefore = 10;
                //tableF.SpacingAfter = 1;


                cell = new PdfPCell(new Phrase("..............................................................", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                //cell.FixedHeight = 100;
                tableF.AddCell(cell);

                cell = new PdfPCell(new Phrase("       ", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                //cell.FixedHeight = 100;
                tableF.AddCell(cell);

                cell = new PdfPCell(new Phrase("", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                //cell.FixedHeight = 100;
                tableF.AddCell(cell);

                cell = new PdfPCell(new Phrase("Nombre y apellido", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                //cell.FixedHeight = 100;
                tableF.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                //cell.FixedHeight = 100;
                tableF.AddCell(cell);

                cell = new PdfPCell(new Phrase("", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                //cell.FixedHeight = 100;
                tableF.AddCell(cell);

                cell = new PdfPCell(new Phrase("Promotor/Asesor", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                //cell.FixedHeight = 100;
                tableF.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                //cell.FixedHeight = 100;
                tableF.AddCell(cell);

                cell = new PdfPCell(new Phrase("", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                //cell.FixedHeight = 100;
                tableF.AddCell(cell);

                //document.Add(tableF);


                Paragraph parrafo16 = new Paragraph("DM-UPS-08-2024", font_texto_bold_8);
                parrafo16.Alignment = Element.ALIGN_RIGHT;
                parrafo16.SpacingBefore = 15;
                parrafo16.SpacingAfter = 5;
                //document.Add(parrafo13);


                ////tabla 5////
                float[] columnWidths5 = { 0.4f, 12, 0.4f };
                PdfPTable table5 = new PdfPTable(columnWidths5);
                table5.WidthPercentage = 100f;
                table5.DefaultCell.UseAscender = true;
                table5.DefaultCell.UseDescender = true;


                //fila 2
                PdfPCell cell5 = new PdfPCell();
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                table5.AddCell(cell5);

                cell5 = new PdfPCell(tableL_2);
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_LEFT;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                cell5.PaddingLeft = 3;
                cell5.PaddingRight = 3;
                cell5.FixedHeight = 40;
                table5.AddCell(cell5);

                cell5 = new PdfPCell();
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                table5.AddCell(cell5);


                //fila 3
                cell5 = new PdfPCell();
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                table5.AddCell(cell5);

                cell5 = new PdfPCell(parrafo11);
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                cell5.PaddingLeft = 3;
                cell5.PaddingRight = 3;
                cell5.FixedHeight = 35;
                table5.AddCell(cell5);

                cell5 = new PdfPCell();
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                table5.AddCell(cell5);

                //fila 4
                cell5 = new PdfPCell();
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                table5.AddCell(cell5);

                cell5 = new PdfPCell(parrafo12);
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                cell5.PaddingLeft = 3;
                cell5.PaddingRight = 3;
                table5.AddCell(cell5);

                cell5 = new PdfPCell();
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                table5.AddCell(cell5);

                //fila 5
                cell5 = new PdfPCell();
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                table5.AddCell(cell5);

                cell5 = new PdfPCell(tableNumero);
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                cell5.PaddingLeft = 3;
                cell5.PaddingRight = 3;
                table5.AddCell(cell5);

                cell5 = new PdfPCell();
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                table5.AddCell(cell5);

                //fila 4
                cell5 = new PdfPCell();
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                table5.AddCell(cell5);

                cell5 = new PdfPCell(parrafo13);
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                cell5.PaddingLeft = 3;
                cell5.PaddingRight = 3;
                table5.AddCell(cell5);

                cell5 = new PdfPCell();
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                table5.AddCell(cell5);



                //fila 5
                cell5 = new PdfPCell();
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                table5.AddCell(cell5);

                cell5 = new PdfPCell(tableNumero2);
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                cell5.PaddingLeft = 3;
                cell5.PaddingRight = 3;
                table5.AddCell(cell5);

                cell5 = new PdfPCell();
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                table5.AddCell(cell5);

                //fila 5
                cell5 = new PdfPCell();
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                table5.AddCell(cell5);

                cell5 = new PdfPCell(tableNumero3);
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                cell5.PaddingLeft = 3;
                cell5.PaddingRight = 3;
                table5.AddCell(cell5);

                cell5 = new PdfPCell();
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                table5.AddCell(cell5);

                //fila 5
                cell5 = new PdfPCell();
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                table5.AddCell(cell5);

                cell5 = new PdfPCell(tableNumero4);
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                cell5.PaddingLeft = 3;
                cell5.PaddingRight = 3;
                table5.AddCell(cell5);

                cell5 = new PdfPCell();
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                table5.AddCell(cell5);

                //fila 5
                cell5 = new PdfPCell();
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                table5.AddCell(cell5);

                cell5 = new PdfPCell(tableNumero5);
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                cell5.PaddingLeft = 3;
                cell5.PaddingRight = 3;
                table5.AddCell(cell5);

                cell5 = new PdfPCell();
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                table5.AddCell(cell5);

                //fila 5
                cell5 = new PdfPCell();
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                table5.AddCell(cell5);

                cell5 = new PdfPCell(parrafo15);
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                cell5.PaddingLeft = 3;
                cell5.PaddingRight = 3;
                table5.AddCell(cell5);

                cell5 = new PdfPCell();
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                table5.AddCell(cell5);

                //fila 5
                cell5 = new PdfPCell();
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                table5.AddCell(cell5);

                cell5 = new PdfPCell(tableNumero6);
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                cell5.PaddingLeft = 3;
                cell5.PaddingRight = 3;
                table5.AddCell(cell5);

                cell5 = new PdfPCell();
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                table5.AddCell(cell5);

                //fila 6
                cell5 = new PdfPCell();
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                table5.AddCell(cell5);

                cell5 = new PdfPCell(tableF);
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                cell5.PaddingLeft = 3;
                cell5.PaddingRight = 3;
                table5.AddCell(cell5);

                cell5 = new PdfPCell();
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                table5.AddCell(cell5);

                //fila 7
                cell5 = new PdfPCell();
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                table5.AddCell(cell5);

                cell5 = new PdfPCell(parrafo16);
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                cell5.PaddingLeft = 3;
                cell5.PaddingRight = 3;
                table5.AddCell(cell5);

                cell5 = new PdfPCell();
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                table5.AddCell(cell5);

                document.Add(table5);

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


        public class PdfPageEventHandler : PdfPageEventHelper
        {
            public override void OnEndPage(PdfWriter writer, Document document)
            {
                // Obtener el contenido del PDF
                PdfContentByte content = writer.DirectContent;

                // Definir las coordenadas del rectángulo de padding
                float x = document.LeftMargin;
                float y = document.BottomMargin;
                float width = document.PageSize.Width - document.LeftMargin - document.RightMargin;
                float height = document.PageSize.Height - document.TopMargin - document.BottomMargin;

                // Dibujar el marco
                content.Rectangle(x, y, width, height);
                content.SetLineWidth(5f); // Establecer el ancho del borde
                content.SetRGBColorStroke(11, 121, 197); // Rojo (R, G, B)
                content.Stroke();
            }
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