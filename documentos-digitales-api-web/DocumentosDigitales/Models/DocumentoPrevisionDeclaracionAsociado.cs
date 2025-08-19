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
    public class DocumentoPrevisionDeclaracionAsociado
    {
        public MemoryStream crearDeclaracionAsociadoPdf(PrevisionEntity entity, string firma_digital)
        {
            MemoryStream arrayOutputStream_o = new MemoryStream();
            Document document = new Document(PageSize.A4);
            try
            {
                LineDash solid = new SolidLine();
                solid.setLineaWidth(0.5f);
                document.SetMargins(15, 15, 20, 20);
                PdfWriter writer = PdfWriter.GetInstance(document, arrayOutputStream_o);
                // Crear el evento OnEndPage
                PdfPageEventHandler pageEventHandler = new PdfPageEventHandler();
                // Establecer el evento OnEndPage en el escritor de PDF
                writer.PageEvent = pageEventHandler;
                document.Open();
                
                int R = 11;
                int G = 121;
                int B = 197;


                Font font_titulo = FontFactory.GetFont(BaseFont.HELVETICA, 12F, Font.BOLD, new iTextSharp.text.BaseColor(R, G, B));
                Font font_texto = FontFactory.GetFont(BaseFont.HELVETICA, 10F, Font.NORMAL, new iTextSharp.text.BaseColor(R, G, B));
                Font font_texto_bold = FontFactory.GetFont(BaseFont.HELVETICA, 10F, Font.BOLD, new iTextSharp.text.BaseColor(R, G, B));
                Font font_texto_bold_9 = FontFactory.GetFont(BaseFont.HELVETICA, 9F, Font.BOLD, new iTextSharp.text.BaseColor(R, G, B));
                Font font_texto_9 = FontFactory.GetFont(BaseFont.HELVETICA, 9F, Font.NORMAL, new iTextSharp.text.BaseColor(R, G, B));
                Font font_texto_bold_8 = FontFactory.GetFont(BaseFont.HELVETICA, 8, Font.BOLD, new iTextSharp.text.BaseColor(R, G, B));
                Font font_texto_8 = FontFactory.GetFont(BaseFont.HELVETICA, 8F, Font.NORMAL, new iTextSharp.text.BaseColor(R, G, B));
                Font font_texto_9_white = FontFactory.GetFont(BaseFont.HELVETICA, 9F, Font.NORMAL, BaseColor.WHITE);
                Font font_texto_10 = FontFactory.GetFont(BaseFont.HELVETICA, 10F, Font.NORMAL, new iTextSharp.text.BaseColor(R, G, B));
                Font font_small_bold = FontFactory.GetFont(BaseFont.HELVETICA, 5, Font.BOLD, new iTextSharp.text.BaseColor(R, G, B));
               

                string texto = "";
                string texto2 = "";
                string texto3= "";
                string texto4 = "";
                string texto5 = "";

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

                float[] columnWidthsL = { 1,1 };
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
                cell.FixedHeight = 20;                
                tableT.AddCell(cell);              

                //document.Add(tableT);
                
                              

                texto = "Mediante la presente, yo ";
                texto += entity.ASOAPEPAT + " " + entity.ASOAPEMAT + " " + entity.ASOAPENOM;
                texto += " identificado(a) con DNI ";
                texto += entity.ASODNI;
                texto += ", siendo profesor(a) nombrado(a)";               
                texto += ", al amparo de lo dispuesto por el artículo 2° incisos";
                texto += " 13, 14, 15 y 24 literal a), el artículo 23°, 24° y demás pertinentes de la Constitución Política del";
                texto += " Perú, y del DS N° 078-65-ED, DS N° 021-88-ED y el DS N° 004-2007-ED y DS N° 010-2014-EF, declaro mi condición";
                texto += " de asociado";
                Paragraph parrafo2 = new Paragraph(texto, font_texto);
                parrafo2.Add(new Chunk("1", font_small_bold).SetTextRise(5f));
                parrafo2.Add(new Chunk(" de la Derrama Magisterial. Así también la voluntad de autorizar el descuento de mis aportes a través de mi planilla única de pagos" +
                    " para lo cual suscribo los documentos o autorizaciones necesarios a fin de que Derrama Magisterial ejecute el cobro por concepto de aportes a partir de" +
                    " la fecha de mi afiliación hasta la fecha de mi cese definitivo del magisterio nacional", font_texto));
                parrafo2.Add(new Chunk("2", font_small_bold).SetTextRise(5f));
                parrafo2.Add(new Chunk(", además de permitirme el acceso a los servicios que Derrama Magisterial brinda a todos sus asociados.", font_texto));
                parrafo2.Add(new Chunk("\n"));
                parrafo2.Add(new Chunk("\n"));
                parrafo2.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo2.SpacingAfter = 5;
                //document.Add(parrafo2);


                texto = "En caso de que mis aportes no puedan ser descontados de la Planilla Única de Pagos por la Instancia de Gestión Educativa Descentralizada (IGED) del" +
                    " Ministerio de Educación correspondiente, deberé cumplir con efectuar oportunamente el pago de mis aportes mensuales como asociado de la Derrama a través de" +
                    " los diversos canales de pago de Derrama Magisterial";

                texto2 = " De igual manera, ";

                texto3 = " a Derrama Magisterial a  realizar dicho descuento a través de la Cuenta de Ahorros o de Haberes que mantenga en la institución financiera o" +
                    " bancaria donde se deposite mi remuneración como profesor(a) nombrado(a) del magisterio nacional. Dicho aporte generará o incrementará mi" +
                    " Fondo de Retiro Previsional";

                texto4 = ", así como tener derecho a los beneficios solidarios (Invalidez y Fallecimiento)";

                texto5 = ", además de permitirme el acceso a los servicios que Derrama Magisterial brinda a todos sus asociados.\n\n" +
                    "La presente declaración se realiza en virtud de lo establecido en la Resolución Ministerial N° 561-93-ED, correspondiente al aporte unitario" +
                    " mensual equivalente al 0.5% de la UIT.";
                   

                Paragraph parrafo3 = new Paragraph(texto, font_texto);
                parrafo3.Add(new Chunk(ObjectUtil.GetStringOrEmpty("2"), font_small_bold).SetTextRise(5f));
                parrafo3.Add(new Chunk(texto2, font_texto));
                parrafo3.Add(new Chunk("AUTORIZO", font_texto));
                parrafo3.Add(new Chunk(texto3, font_texto));
                parrafo3.Add(new Chunk(ObjectUtil.GetStringOrEmpty("3"), font_small_bold).SetTextRise(5f));
                parrafo3.Add(new Chunk(texto4, font_texto));
                parrafo3.Add(new Chunk(ObjectUtil.GetStringOrEmpty("4"), font_small_bold).SetTextRise(5f));
                parrafo3.Add(new Chunk(texto5, font_texto));
                parrafo3.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo3.SpacingAfter = 5;
                //document.Add(parrafo3);

                Paragraph parrafo4 = new Paragraph("Asimismo, por medio del presente documento autorizo al uso de mis datos personales conforme a la Ley N° 29733 Ley de Protección de Datos Personales dentro de los alcances referidos en el presente documento", font_texto);
                parrafo4.Add(new Chunk("(*)", font_texto_bold_8).SetTextRise(3f));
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

                Paragraph parrafo4_1 = new Paragraph("Atentamente,", font_texto);
                parrafo4_1.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo4_1.SpacingAfter = 5;


                
                Paragraph parrafo4_2 = new Paragraph(new Chunk("(X)", font_texto));
                parrafo4_2.Add(new Paragraph(" Autorizo el uso de mi firma electrónica para el presente documento y formato N° 01: Autorización de Descuento mediante planilla Única de Pago.", font_texto));
                parrafo4_2.Alignment = Element.ALIGN_JUSTIFIED;
                                               

                Paragraph parrafo001 = new Paragraph("Dirección domiciliaria: " + entity.ASODIR, font_texto_8);
                parrafo001.SpacingAfter = 1;
                //document.Add(parrafo001);

                Paragraph parrafo002 = new Paragraph("\nDpto./Prov./Dist.: " + entity.DPTO + "/ " + entity.PROVINCIA + "/ " + entity.DISTRITO + "                Referencia: "+ entity.DESREFVIV, font_texto_8);
                parrafo002.SpacingAfter = 1;
                //document.Add(parrafo002);

                Paragraph parrafo003 = new Paragraph("\nTeléfono Fijo:                    Celular: " + entity.CELULAR + "     Email: " + entity.CORREO, font_texto_8);
                parrafo003.SpacingAfter = 1;
                //document.Add(parrafo003);

                Paragraph parrafo004 = new Paragraph("\nCentro Educativo: " + entity.NOMCENEDU, font_texto_8);
                parrafo004.SpacingAfter = 1;
                //document.Add(parrafo004);

                Paragraph parrafo005 = new Paragraph("\nAño de Nombramiento: " + entity.ASOFRESNOM + "                          Resolución de Nombramiento N°: " + entity.ASORESNOM, font_texto_8);
                parrafo005.SpacingAfter = 1;
                //document.Add(parrafo005);
                //document.Add(parrafo6);

                Paragraph parrafo7 = new Paragraph(new Chunk("(1)", font_texto_bold_8).SetTextRise(3f));
                texto = " El docente asociado podrá suscribir su Carta de Designación de Beneficiarios y renovarla cuantas veces sea necesario, de conformidad al" +
                    " Artículo 7° del Estatuto de la Derrama Magisterial.";                
                parrafo7.Add(new Chunk(texto, font_texto_9));
                parrafo7.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo7.SpacingAfter = 5;
                //document.Add(parrafo7); 

                Paragraph parrafo8 = new Paragraph(new Chunk("(2)", font_texto_bold_8).SetTextRise(3f));
                parrafo8.Add(new Chunk(ObjectUtil.GetStringOrEmpty("Canales de pago de aportes de DM:"), font_texto_bold_9));
                texto2 = " En las ventanillas de las oficinas desconcentradas de Derrama Magisterial y otras entidades financieras o bancarias.";
                parrafo8.Add(new Chunk(texto2, font_texto_9));
                parrafo8.Alignment = Element.ALIGN_JUSTIFIED;
                //parrafo.SpacingAfter = 10;
                //document.Add(parrafo8);

                Paragraph parrafo9 = new Paragraph(new Chunk("(3)", font_texto_bold_8).SetTextRise(3f));
                parrafo9.Add(new Chunk(ObjectUtil.GetStringOrEmpty("Beneficio por Retiro."), font_texto_bold_9));
                texto2 = " Compuesto por los aportes realizados durante los años de servicio, acumulados en la Cuenta Individual, así como los intereses mensuales y" +
                    " los bonus trimestrales otorgados por la Derrama Magisterial a modo de reparto de utilidades.";
                parrafo9.Add(new Chunk(texto2, font_texto_9));
                parrafo9.Alignment = Element.ALIGN_JUSTIFIED;
                //parrafo.SpacingAfter = 10;

                Paragraph parrafo10 = new Paragraph(new Chunk("(4)", font_texto_bold_8).SetTextRise(3f));
                parrafo10.Add(new Chunk(ObjectUtil.GetStringOrEmpty("Beneficios por Invalidez o Fallecimiento."), font_texto_bold_9));
                texto2 = " Compuesto por los aportes acumulados en la Cuenta Individual, más un monto adicional asignado por la Derrama Magisterial, el cual" +
                    " es calculado con el valor de la UIT (Unidad Impositiva Tributaria) vigente a la fecha del cese.";
                parrafo10.Add(new Chunk(texto2, font_texto_9));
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
                cell2.FixedHeight = 40;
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
                cell2.PaddingLeft = 10;
                cell2.PaddingRight = 10; 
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

                cell2 = new PdfPCell(parrafo3);
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.PaddingLeft = 10;
                cell2.PaddingRight = 10; 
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
                cell2.PaddingLeft = 10;
                cell2.PaddingRight = 10;
                cell2.FixedHeight = 45;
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
                cell2.PaddingLeft = 10;
                cell2.PaddingRight = 10;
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
                cell2.PaddingLeft = 10;
                cell2.PaddingRight = 10;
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
                    cell2.FixedHeight = 32;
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
                cell2.PaddingLeft = 10;
                cell2.PaddingRight = 10;               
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
                cell2.PaddingLeft = 10;
                cell2.PaddingRight = 10;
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
                cell2.PaddingLeft = 10;
                cell2.PaddingRight = 10;                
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
                cell2.PaddingLeft = 10;
                cell2.PaddingRight = 10;                
                table2.AddCell(cell2);

                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                table2.AddCell(cell2);

                //fila 14
                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                table2.AddCell(cell2);

                cell2 = new PdfPCell(parrafo005);
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_LEFT;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.PaddingLeft = 10;
                cell2.PaddingRight = 10;
                cell2.FixedHeight = 30;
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

                cell2 = new PdfPCell(parrafo7);
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.PaddingLeft = 10;
                cell2.PaddingRight = 10; 
                table2.AddCell(cell2);

                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                table2.AddCell(cell2);


                //fila 16
                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                table2.AddCell(cell2);

                cell2 = new PdfPCell(parrafo8);
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.PaddingLeft = 10;
                cell2.PaddingRight = 10; 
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
                cell2.PaddingLeft = 10;
                cell2.PaddingRight = 10; 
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
                cell2.PaddingLeft = 10;
                cell2.PaddingRight = 10;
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
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                cell.FixedHeight = 20;
                tableL_2.AddCell(cell);               

                Paragraph parrafo11 = new Paragraph("INFORMACIÓN SOBRE EL MARCO LEGAL DEL FONDO DE DERRAMA MAGISTERIAL", font_titulo);
                parrafo11.Alignment = Element.ALIGN_CENTER;
                parrafo11.SpacingAfter = 50;
                //document.Add(parrafo11);


                Paragraph parrafo12 = new Paragraph("1.- Constitución Política del Perú / Capítulo I, Derechos Fundamentales de la Persona:\n\n", font_texto_bold_9);
                parrafo12.Add(new Chunk("Artículo 2°.", font_texto_bold_9));
                parrafo12.Add(new Chunk("Toda persona tiene derecho:\n", font_texto_9));
                parrafo12.Add(new Chunk("°", font_texto_bold_9).SetTextRise(-1.9f));
                parrafo12.Add(new Chunk(" A asociarse y a constituir fundaciones y diversas formas de organización jurídica sin fines de lucro, sin", font_texto_9));
                parrafo12.Add(new Chunk(" autorización previa\n", font_texto_9));
                parrafo12.Add(new Chunk(" y con arreglo a ley. No pueden ser disueltas por resolución administrativa.\n", font_texto_9));
                parrafo12.Add(new Chunk("°", font_texto_bold_9).SetTextRise(-1.9f));
                parrafo12.Add(new Chunk(" A contratar con fines lícitos, siempre que no se contravengan leyes de orden público.\n", font_texto_9));
                parrafo12.Add(new Chunk("°", font_texto_bold_9).SetTextRise(-1.9f));
                parrafo12.Add(new Chunk(" A trabajar libremente, con sujeción a ley.\n", font_texto_9));
                parrafo12.Add(new Chunk("°", font_texto_bold_9).SetTextRise(-1.9f));
                parrafo12.Add(new Chunk(" A la libertad y a la seguridad personal. En consecuencia: a) Nadie está obligado a hacer lo que la", font_texto_9));
                parrafo12.Add(new Chunk(" ley no manda, ni\n", font_texto_9));
                parrafo12.Add(new Chunk(" impedido de hacer lo que ella no prohíbe.\n\n", font_texto_9));
                parrafo12.Add(new Chunk("Artículo 23°.", font_texto_bold_9));
                texto = " Referido a la función del Estado de atender prioritariamente el trabajo y promover las condiciones";
                texto += " para el progreso social y económico, políticas de fomento del empleo productivo y de educación para el trabajo.";
                texto += "“Ninguna relación laboral puede limitar el ejercicio de los derechos constitucionales, ni desconocer o rebajar";
                texto += " la dignidad del trabajador...”\n\n";
                parrafo12.Add(new Chunk(texto, font_texto_9));
                parrafo12.Add(new Chunk("Artículo 24°.", font_texto_bold_9));
                texto = " Referido al derecho del trabajador a una remuneración equitativa y suficiente, que procure, para él";
                texto += " y su familia, el bienestar material y espiritual. “El pago de la remuneración y de los beneficios sociales del";
                texto += " trabajador tiene prioridad sobre cualquiera otra obligación del empleador…”\n\n\n";
                parrafo12.Add(new Chunk(texto, font_texto_9));
                parrafo12.Add(new Chunk("2.- Decreto Supremo N° 78-65 / Norma que crea Derrama Magisterial:\n\n", font_texto_bold_9));
                parrafo12.Add(new Chunk("Artículo 1°.", font_texto_bold_9));
                parrafo12.Add(new Chunk(" Establézcase la Derrama Magisterial a partir del primero de enero de 1965.\n", font_texto_9));
                parrafo12.Add(new Chunk("Artículo 2°.", font_texto_bold_9));
                parrafo12.Add(new Chunk(" La Derrama Magisterial comprenderá a todos los docentes peruanos del Servicio Oficial, sin distinción", font_texto_9));
                parrafo12.Add(new Chunk(" de niveles, clases o categorías.\n\n\n", font_texto_9));
                parrafo12.Add(new Chunk("3.- Decreto Supremo 021-88-ED / Estatuto de Derrama Magisterial:\n\n", font_texto_bold_9));
                parrafo12.Add(new Chunk("Capítulo I.", font_texto_bold_9));
                parrafo12.Add(new Chunk(" De su finalidad, objetivos y duración\n", font_texto_9));                
                parrafo12.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo12.SpacingBefore = 5;
                //document.Add(parrafo12);


                Paragraph parrafo13 = new Paragraph("Artículo 3°.", font_texto_bold_9);                
                parrafo13.Add(new Chunk(" Son objetivos de Derrama Magisterial: a) Atender la Seguridad y Bienestar Social de sus asociados elevando la", font_texto_9));
                parrafo13.Add(new Chunk(" calidad de vida del Maestro. b) Otorgar servicios de Previsión Social, Crédito Social", font_texto_9));
                parrafo13.Add(new Chunk(", Cultura Social,", font_texto_9));
                parrafo13.Add(new Chunk(" Inversión Social y Vivienda.\n\n", font_texto_9));
                parrafo13.Add(new Chunk("Capítulo VI.", font_texto_bold_9));
                parrafo13.Add(new Chunk(" Del Régimen Económico: Patrimonio\n", font_texto_9));
                parrafo13.Add(new Chunk("Artículo 32°.", font_texto_bold_9));
                parrafo13.Add(new Chunk("Los fondos de Derrama Magisterial se aplicarán en los  siguientes conceptos: a) De", font_texto_9));
                parrafo13.Add(new Chunk(" atención a beneficiarios. b) De administración. c) De inversión y servicios.\n\n", font_texto_9));
                parrafo13.Add(new Chunk("Capítulo VII.", font_texto_bold_9));
                parrafo13.Add(new Chunk(" De las Aportaciones\n", font_texto_9));
                parrafo13.Add(new Chunk("Artículo 35°.", font_texto_bold_9));
                parrafo13.Add(new Chunk(" Los aportes se descontarán mensualmente mediante la Planilla Única de Pagos del Ministerio", font_texto_9));
                parrafo13.Add(new Chunk(" de Educación y por cuotas completas en todos los casos y mientras el docente permanezca en el servicio activo.\n\n", font_texto_9));
                parrafo13.Add(new Chunk("Capítulo VIII.", font_texto_bold_9));
                parrafo13.Add(new Chunk(" De los Servicios\n", font_texto_9));
                parrafo13.Add(new Chunk("Artículo 37°.", font_texto_bold_9));
                parrafo13.Add(new Chunk(" El Programa de Previsión Social cubre los siguientes riesgos: 1. Fallecimiento. 2. Invalidez.", font_texto_9));
                parrafo13.Add(new Chunk(" 3. Retiro.\n\n\n", font_texto_9));
                parrafo13.Add(new Chunk("4.- Resolución Ministerial N° 561-93-ED / Establece aporte unitario mensual en 0.5% de la UIT:\n\n", font_texto_bold_9));
                parrafo13.Add(new Chunk("Artículo 1°.", font_texto_bold_9));
                parrafo13.Add(new Chunk(" El aporte unitario mensual de cada docente será el correspondiente al 0.5% de la Unidad Impositiva Tributaria (UIT).\n", font_texto_9));
                parrafo13.Add(new Chunk("Artículo 2°.", font_texto_bold_9));
                parrafo13.Add(new Chunk(" El aporte señalado en el artículo 34° del Estatuto de Derrama Magisterial, modificado por el artículo 1°", font_texto_9));
                parrafo13.Add(new Chunk("de la presente Resolución Ministerial, tendrá vigencia a partir del 1° de agosto de 1993.\n\n", font_texto_9));
                parrafo13.Add(new Chunk("5.- Decreto Supremo N° 004-2007-ED / Establece disposiciones para simplificar el desarrollo de planillas"
                                       + " de remuneraciones del personal docente del Sector Educación.\n\n", font_texto_bold_9));
                parrafo13.Add(new Chunk("6.- Decreto Supremo N° 010-2014-EF / Aprueban normas reglamentarias para que las entidades públicas"
                                       + " realicen afectaciones en la Planilla Única de Pagos.\n\n", font_texto_bold_9));
                parrafo13.Add(new Chunk("7.- Oficio Múltiple N° 030-2017-MINEDU/VMGP-DIGEDD-DITEN correspondiente al uso obligatorio del"
                                       + "  \"Formato 01: Autorización de Descuento Mediante la Planilla Única de Pago\". ", font_texto_bold_9));
                parrafo13.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo13.SpacingBefore = 5;
                //document.Add(parrafo13);

                //tabla texto dividido    
                float[] columnWidthsd = { 1, 0.05f, 1 };
                PdfPTable table_d = new PdfPTable(columnWidthsd);
                table_d.WidthPercentage = 100f;
                table_d.DefaultCell.UseAscender = true;
                table_d.DefaultCell.UseDescender = true;
                table_d.SpacingBefore = 10;

                cell = new PdfPCell(parrafo12);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                cell.FixedHeight = 430;
                table_d.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                table_d.AddCell(cell);  

                cell = new PdfPCell(parrafo13);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                table_d.AddCell(cell);              

                //texto final
                Paragraph parrafo14 = new Paragraph("", font_texto_bold_9);
                parrafo14.Add(new Chunk("(*)", font_texto_bold_8).SetTextRise(3f));
                parrafo14.Add(new Chunk("Mediante la suscripción del presente documento, y de acuerdo a la Ley N° 29733 - Ley de Protección de Datos Personales y su Reglamento, aprobado por DS N° 003-2013- JUS, autorizo y otorgo mi consentimiento libre, previo, expreso, inequívoco e informado a Derrama Magisterial para que esta pueda utilizar mis datos personales proporcionados (incluyendo datos sensibles y/o aquellos que pudieran encontrarse en fuentes accesibles para el público o los que hayan sido válidamente obtenidos de terceros) con fines de tratamiento, supresión, transferencia y/o transmisión transfronteriza, con el objeto de: a) desarrollar acciones comerciales, estudios de mercado, elaboración de perfiles de compra y evaluaciones financieras, b) la remisión directa o por intermedio de terceras (por medios físicos, electrónicos o telefónicos) de publicidad, información, obsequios, ofertas y/o promociones (personalizadas o generales) de productos y/o servicios de Derrama Magisterial y c) el almacenamiento y tratamiento de datos con fines estadísticos y/o históricos. Declaro haber sido informado sobre mi derecho a revocar mi autorización en cualquier momento, así como a ejercer mis derechos de acceso, rectificación, cancelación y oposición para el tratamiento de mis datos personales. Para ejercer estos derechos, o cualquier otro previsto en las normas referidas a la protección de sus datos personales, deberé enviar un correo electrónico a protecciondatos@derrama.org.pe con mis datos personales y adjuntando la copia de mi DNI. En caso de requerir mayor información, podré consultarlo en https://www.derrama.org.pe/politicas-de-proteccion-de-datos-personales/", font_texto_8));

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

                cell = new PdfPCell(new Phrase("..............................................................", font_texto_9));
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

                cell = new PdfPCell(new Phrase("Sello y firma", font_texto_9));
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

                cell = new PdfPCell(new Phrase("Supervisor o responsable", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                //cell.FixedHeight = 100;
                tableF.AddCell(cell);
                 
                //document.Add(tableF);


                Paragraph parrafo15= new Paragraph("\n(El sello y firma del supervisor o responsable validará el correcto llenado de la Declaración de Asociado)                   DM-UPS-01-2022", font_texto_bold_8);
                parrafo13.SpacingBefore = 15; 
                parrafo13.SpacingAfter = 5;
                //document.Add(parrafo13);


                ////tabla 5////
                float[] columnWidths5 = { 0.4f, 12, 0.4f };
                PdfPTable table5 = new PdfPTable(columnWidths5);
                table5.WidthPercentage = 100f;
                table5.DefaultCell.UseAscender = true;
                table5.DefaultCell.UseDescender = true;

                //fila 1
                PdfPCell cell5 = new PdfPCell();
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                table5.AddCell(cell5);

                cell5 = new PdfPCell();
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                cell5.PaddingLeft = 10;
                cell5.PaddingRight = 10;
                cell5.FixedHeight = 20;
                table5.AddCell(cell5);

                cell5 = new PdfPCell();
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                table5.AddCell(cell5);

                //fila 2
                cell5 = new PdfPCell();
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                table5.AddCell(cell5);

                cell5 = new PdfPCell(tableL_2);
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                cell5.PaddingLeft = 10;
                cell5.PaddingRight = 10;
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
                cell5.PaddingLeft = 10;
                cell5.PaddingRight = 10;
                cell5.FixedHeight = 25;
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

                cell5 = new PdfPCell(table_d);
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                cell5.PaddingLeft = 10;
                cell5.PaddingRight = 10;
                cell5.FixedHeight = 445;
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

                cell5 = new PdfPCell(parrafo14);
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                cell5.PaddingLeft = 10;
                cell5.PaddingRight = 10;
                cell5.FixedHeight = 150;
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
                cell5.PaddingLeft = 10;
                cell5.PaddingRight = 10;
                cell5.FixedHeight = 50;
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

                cell5 = new PdfPCell(parrafo15);
                cell5.Border = PdfPCell.NO_BORDER;
                cell5.HorizontalAlignment = Element.ALIGN_CENTER;
                cell5.VerticalAlignment = Element.ALIGN_CENTER;
                cell5.PaddingLeft = 10;
                cell5.PaddingRight = 10;
                cell5.FixedHeight = 30;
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