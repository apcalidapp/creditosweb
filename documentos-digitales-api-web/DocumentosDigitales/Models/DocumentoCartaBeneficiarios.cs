using iTextSharp.text;
using iTextSharp.text.pdf;
using iTextSharp.tool.xml.html.table;
using System;
using System.Collections.Generic;
using System.IO;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class DocumentoCartaBeneficiarios
    {
        public MemoryStream crearCartaBeneficiariosPdf(CartaBeneficiariosCabEntity obj,List<CartaBeneficiariosDetEntity> beneficiarios)
        {
            MemoryStream arrayOutputStream_o = new MemoryStream();
            Document document = new Document(PageSize.A4);
            try
            {
                LineDash solid = new SolidLine();
                solid.setLineaWidth(0.5f);
                RoundRectangle rr = new RoundRectangle();

                PdfWriter writer = PdfWriter.GetInstance(document, arrayOutputStream_o);
                document.SetMargins(40, 40, 20, 20);                
                document.Open();

                int R = 11;
                int G = 121;
                int B = 197;

                Font font_titulo = FontFactory.GetFont(BaseFont.HELVETICA, 12F, Font.BOLD, new iTextSharp.text.BaseColor(R, G, B));
                Font font_texto = FontFactory.GetFont(BaseFont.HELVETICA, 11F, Font.NORMAL, new iTextSharp.text.BaseColor(R, G, B));
                Font font_texto_bold = FontFactory.GetFont(BaseFont.HELVETICA, 11F, Font.BOLD, new iTextSharp.text.BaseColor(R, G, B));
                Font font_texto_bold_9 = FontFactory.GetFont(BaseFont.HELVETICA, 9F, Font.BOLD, new iTextSharp.text.BaseColor(R, G, B));
                Font font_texto_9 = FontFactory.GetFont(BaseFont.HELVETICA, 9F, Font.NORMAL, new iTextSharp.text.BaseColor(R, G, B));
                Font font_texto_8_white = FontFactory.GetFont(BaseFont.HELVETICA, 8F, Font.NORMAL, BaseColor.WHITE);
                Font font_texto_8 = FontFactory.GetFont(BaseFont.HELVETICA, 8F, Font.NORMAL, new iTextSharp.text.BaseColor(R, G, B));
                Font font_small_bold = FontFactory.GetFont(BaseFont.HELVETICA, 5, Font.BOLD, new iTextSharp.text.BaseColor(R, G, B));
                Font font_small_bold_2 = FontFactory.GetFont(BaseFont.HELVETICA, 8, Font.BOLD, new iTextSharp.text.BaseColor(R, G, B));
                                
                string texto = "";
                //pagina 1    
                
                ////TABLA 1////
                float[] columnWidths1 = { 0.4f, 12, 0.4f };
                PdfPTable table1 = new PdfPTable(columnWidths1);
                table1.WidthPercentage = 110;
                table1.DefaultCell.UseAscender = true;
                table1.DefaultCell.UseDescender = true;
                
                PdfPCell cell1 = new PdfPCell();
                cell1 = new PdfPCell();
                cell1.Border = PdfPCell.NO_BORDER;
                cell1.HorizontalAlignment = Element.ALIGN_CENTER;
                cell1.VerticalAlignment = Element.ALIGN_CENTER;
                cell1.BackgroundColor = new iTextSharp.text.BaseColor(R, G, B); 
                cell1.FixedHeight = 20;
                table1.AddCell(cell1);

                cell1 = new PdfPCell();
                cell1.Border = PdfPCell.NO_BORDER;
                cell1.HorizontalAlignment = Element.ALIGN_CENTER;
                cell1.VerticalAlignment = Element.ALIGN_CENTER;
                cell1.BackgroundColor = new iTextSharp.text.BaseColor(R, G, B); 
                cell1.FixedHeight = 20;
                table1.AddCell(cell1);

                cell1 = new PdfPCell();
                cell1.Border = PdfPCell.NO_BORDER;
                cell1.HorizontalAlignment = Element.ALIGN_CENTER;
                cell1.VerticalAlignment = Element.ALIGN_CENTER;
                cell1.BackgroundColor = new iTextSharp.text.BaseColor(R, G, B); cell1.FixedHeight = 20;
                table1.AddCell(cell1);

                document.Add(table1);

                //logo
                float[] columnWidthslogo = { 10f };
                PdfPTable tablelogo = new PdfPTable(columnWidthslogo);
                tablelogo.WidthPercentage = 80;
                tablelogo.DefaultCell.UseAscender = true;
                tablelogo.DefaultCell.UseDescender = true;
                tablelogo.SpacingBefore = 10;

                string thisApp = HttpContext.Current.Request.PhysicalApplicationPath.ToString();
                Image img = Image.GetInstance(thisApp + "/Img/logodmdocumento.png");
                img.ScaleToFit(200, 33);

                PdfPCell cell = new PdfPCell(img);                
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                cell.FixedHeight = 20;
                tablelogo.AddCell(cell);
                
                //document.Add(tableT);

                
                //titulo
                float[] columnWidthsT = { 10f };
                PdfPTable tableT = new PdfPTable(columnWidthsT);
                tableT.WidthPercentage = 80;
                tableT.DefaultCell.UseAscender = true;
                tableT.DefaultCell.UseDescender = true;
                tableT.SpacingBefore = 10;

                cell = new PdfPCell();
                cell = new PdfPCell(new Phrase("CARTA DE DESIGNACIÓN DE BENEFICIARIOS", font_titulo));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                cell.FixedHeight = 20;                
                tableT.AddCell(cell);
                

                string dia = obj.FEGRECEPCION.Substring(0,2);
                string mes = getMesNombre(obj.FEGRECEPCION);
                string anio = obj.FEGRECEPCION.Substring(6, 4);

                Paragraph parrafo = new Paragraph("\n Fecha: "+ dia +"  de "+ mes + " del "+ anio, font_texto);
                parrafo.Alignment = Element.ALIGN_RIGHT;
                parrafo.SpacingAfter = 5;

                Paragraph parrafo1 = new Paragraph("Señor", font_texto);
                parrafo1.Alignment = Element.ALIGN_LEFT;
                parrafo1.SpacingAfter = 5;

                Paragraph parrafo2 = new Paragraph("Gerente General de Derrama Magisterial", font_texto);
                parrafo2.Alignment = Element.ALIGN_LEFT;
                parrafo2.SpacingAfter = 5;
                //document.Add(parrafo1);

                Paragraph parrafo3 = new Paragraph("Presente.-", font_texto);
                parrafo3.Alignment = Element.ALIGN_LEFT;
                parrafo3.SpacingAfter = 5;
                //document.Add(parrafo1);

                texto = "Mediante la presente, yo "+ obj.ASOAPENOM; 
                texto+= " identificado(a) con DNI "+ obj.ASODNI +", y con domicilio en "+obj.ASODIR;
                texto += " del distrito de " + obj.ZIPDES  + ", provincia de " + obj.CIUDDES;
                texto += " departamento de " + obj.DPTODES + ", con telefono(s) " + obj.CELULAR + ", con correo electrónico ";
                texto+= obj.CORREO +", afiliado a Derrama Magisterial y nombrado desde el año "+ obj.ANIONOM +", manifiesto lo siguiente:";                          
                Paragraph parrafo4 = new Paragraph(texto, font_texto);
                //document.Add(parrafo4);
               
                             
                texto = "Que con el solo y único propósito de salvaguardar mi beneficio en caso de fallecimiento, y estando en pleno uso de mis facultades y por";
                texto += " propia y legítima voluntad, designo como único(s) beneficiario(s) a la(s) siguiente(s) persona(s): "; 
                Paragraph parrafo5 = new Paragraph(texto, font_texto);
                //document.Add(parrafo5);


                //tabla para agregar los beneficiarios
                float[] columnWidthsBene = { 13f, 6, 3, 3 };
                PdfPTable tableBene = new PdfPTable(columnWidthsBene);
                tableBene.WidthPercentage = 80;
                tableBene.DefaultCell.UseAscender = true;
                tableBene.DefaultCell.UseDescender = true;
                tableBene.SpacingBefore = 5;
             
                cell = new PdfPCell(new Phrase("Nombres y apellidos de mis beneficiarios", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell.FixedHeight = 20;
                tableBene.AddCell(cell);

                cell = new PdfPCell(new Phrase("Parentesco", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell.FixedHeight = 20;
                tableBene.AddCell(cell);

                cell = new PdfPCell(new Phrase("DNI", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell.FixedHeight = 20;
                tableBene.AddCell(cell);

                cell = new PdfPCell(new Phrase("Porcentaje(%)", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                cell.FixedHeight = 20;
                tableBene.AddCell(cell);

                
                foreach(CartaBeneficiariosDetEntity ben in beneficiarios){
                    string segnombre = "";
                    if (ben.SEGUNDONOM != null)
                        segnombre = ben.SEGUNDONOM.Trim().ToUpper();

                    cell = new PdfPCell(new Phrase(Convert.ToInt32(ben.NRO) + ". " + ben.PRIMERNOM.Trim().ToUpper() + ' ' + segnombre + ' ' + ben.APEPAT.Trim().ToUpper() + ' ' + ben.APEMAT.Trim().ToUpper(), font_texto_9));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.FixedHeight = 20;
                    tableBene.AddCell(cell);

                    string parentesco = "";
                    if (ben.CODPAR.Equals("09"))
                        parentesco = ben.PARENTESCO.Trim().ToUpper();

                    else
                        parentesco = ben.DESPAR.Trim().ToUpper();

                    cell = new PdfPCell(new Phrase(parentesco, font_texto_9));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.FixedHeight = 20;
                    tableBene.AddCell(cell);

                    cell = new PdfPCell(new Phrase(ben.DNI_BEN, font_texto_9));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.FixedHeight = 20;
                    tableBene.AddCell(cell);

                    cell = new PdfPCell(new Phrase(ben.PORCENTAJE+"%", font_texto_9));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.FixedHeight = 20;
                    tableBene.AddCell(cell);
                }
                                

                ////document.Add(tableBene);

                //tabla linea total
                float[] columnWidthsTotal = { 10f, 6, 3, 3 };
                PdfPTable tableTotal = new PdfPTable(columnWidthsTotal);
                tableTotal.WidthPercentage = 80;
                tableTotal.DefaultCell.UseAscender = true;
                tableTotal.DefaultCell.UseDescender = true;
                tableTotal.SpacingBefore = 2;

                cell = new PdfPCell(new Phrase("Total del beneficio designado", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                cell.FixedHeight = 20;
                tableTotal.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                cell.FixedHeight = 20;
                tableTotal.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                cell.FixedHeight = 20;
                tableTotal.AddCell(cell);

                cell = new PdfPCell(new Phrase("100%", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                cell.FixedHeight = 20;
                tableTotal.AddCell(cell);

                //document.Add(tableTotal);


                texto = "Finalmente, a partir  de la recepción de la presente, dejo sin efecto cualquier otro documento sobre este tema suscrito con";
                texto += " anterioridad, autorizando el uso de mi firma electrónica para el presente documento.";
                Paragraph parrafo6 = new Paragraph(texto, font_texto);
                parrafo6.SpacingAfter = 15;
                ////document.Add(parrafo6);

                Paragraph parrafo7 = new Paragraph("Atentamente;", font_texto);
                parrafo6.SpacingAfter = 30;
                //document.Add(parrafo6);


                //tabla notas
                float[] columnWidthsNotas = { 12 };
                PdfPTable tableNotas = new PdfPTable(columnWidthsNotas);
                tableNotas.WidthPercentage = 100;
                tableNotas.DefaultCell.UseAscender = true;
                tableNotas.DefaultCell.UseDescender = true;
                tableNotas.SpacingBefore = 5;

                cell = new PdfPCell(new Phrase("Notas:", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.FixedHeight = 15;
                tableNotas.AddCell(cell);

                texto = "1. Para la presentación del documento, la firma podrá ser autenticada, es decir, firmada en la misma oficina ante un personal de Derrama Magisterial. Asimismo";
                texto += " deberá adjuntar copia simple del DNI del docente titular.";
                cell = new PdfPCell(new Phrase(texto, font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.FixedHeight = 50;
                tableNotas.AddCell(cell);               

                texto = "2. La Carta de Designación de Beneficios podrá ser renovada cuantas veces sea necesario, de conformidad con le Artículo 7° del Estatuto de";
                texto += " Derrama Magisterial.";
                cell = new PdfPCell(new Phrase(texto, font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.FixedHeight = 40;
                tableNotas.AddCell(cell);

                texto = "3. En caso de beneficiarios menores de edad, se aperturará una cuenta de ahorros a nombre del menor, en la cual se depositará el beneficio";
                texto += " y estará disponible a su mayoría de edad.";
                cell = new PdfPCell(new Phrase(texto, font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.FixedHeight = 40;
                tableNotas.AddCell(cell);

                //document.Add(tableNotas);


                //Tabla para la Firma electronica 
                Image image = Image.GetInstance(obj.FOTO);
                image.ScaleToFit(50, 200);

                float[] column_widths = { 3.7f, 1.5f };
                PdfPTable table_imagen = new PdfPTable(column_widths);
                table_imagen.WidthPercentage = 100f;
                table_imagen.DefaultCell.UseAscender = true;
                table_imagen.DefaultCell.UseDescender = true;

                cell = new PdfPCell(new Phrase("FIRMA ELECTRÓNICA", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(solid, null, solid, null);
                table_imagen.AddCell(cell);

                cell = new PdfPCell(image);
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(null, solid, solid, solid);
                cell.Rowspan = 5;
                cell.Padding = 2;
                table_imagen.AddCell(cell);

                cell = new PdfPCell(new Phrase(ObjectUtil.GetStringOrEmpty(obj.ASOAPENOM), font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(solid, null, null, null);
                table_imagen.AddCell(cell);

                cell = new PdfPCell(new Phrase("DNI : " + obj.ASODNI, font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(solid, null, null, null);
                table_imagen.AddCell(cell);

                cell = new PdfPCell(new Phrase(obj.TOKEN, font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(solid, null, null, null);
                table_imagen.AddCell(cell);

                cell = new PdfPCell(new Phrase(obj.FECREG_FIRMA_BIO, font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.CellEvent = new CustomBorder(solid, null, null, solid);
                table_imagen.AddCell(cell);

                //document.Add(table_imagen);

                float[] columnWidths_firma = { 0.5f, 1.3f, 0.5f };
                PdfPTable table = new PdfPTable(columnWidths_firma);
                table.WidthPercentage = 100;
                table.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;
                table.SpacingAfter = 5;
                table.SpacingBefore = 20;

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table.AddCell(cell);

                cell = new PdfPCell(table_imagen);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                table.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                table.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                table.AddCell(cell);

                cell = new PdfPCell(new Phrase("FIRMA DEL QUE AUTORIZA", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                table.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                table.AddCell(cell);

                //document.Add(table);

                //tabla final contiene: Tabla notas y tabla firma
                float[] columnWidthsFinal = { 4.5f, 8.5f };
                PdfPTable tableFinal = new PdfPTable(columnWidthsFinal);
                tableFinal.WidthPercentage = 100;
                tableFinal.DefaultCell.UseAscender = true;
                tableFinal.DefaultCell.UseDescender = true;
                tableFinal.SpacingBefore = 5;

                cell = new PdfPCell(tableNotas);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.FixedHeight = 160;
                tableFinal.AddCell(cell);                

                cell = new PdfPCell(table);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.FixedHeight = 160;                
                tableFinal.AddCell(cell);

                Paragraph parrafo8 = new Paragraph("DM-UPS03-2020", font_texto_9);
                parrafo8.Alignment = Element.ALIGN_RIGHT;

                ////TABLA 2////      
                float[] columnWidths2 = { 0.4f, 12, 0.4f };
                PdfPTable table2 = new PdfPTable(columnWidths2);
                table2.WidthPercentage = 110;                
                table2.DefaultCell.UseAscender = true;
                table2.DefaultCell.UseDescender = true;

                //fila 1
                PdfPCell cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.BackgroundColor = new iTextSharp.text.BaseColor(R, G, B); 
                table2.AddCell(cell2);                

                cell2 = new PdfPCell(tablelogo);
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.PaddingLeft = 10;
                cell2.PaddingRight = 10;
                cell2.FixedHeight = 30;
                table2.AddCell(cell2);

                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.BackgroundColor = new iTextSharp.text.BaseColor(R, G, B); 
                table2.AddCell(cell2);

                //fila 2
                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.BackgroundColor = new iTextSharp.text.BaseColor(R, G, B);
                table2.AddCell(cell2);

                cell2 = new PdfPCell(tableT);
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.PaddingLeft = 10;
                cell2.PaddingRight = 10;
                cell2.FixedHeight = 30;
                table2.AddCell(cell2);

                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.BackgroundColor = new iTextSharp.text.BaseColor(R, G, B);
                table2.AddCell(cell2);

                //fila 3
                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.BackgroundColor = new iTextSharp.text.BaseColor(R, G, B); 
                table2.AddCell(cell2);

                cell2 = new PdfPCell(parrafo);
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.PaddingLeft = 10;
                cell2.PaddingRight = 10;
                cell2.FixedHeight = 30;
                table2.AddCell(cell2);

                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.BackgroundColor = new iTextSharp.text.BaseColor(R, G, B); 
                table2.AddCell(cell2);


                //fila 4
                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.BackgroundColor = new iTextSharp.text.BaseColor(R, G, B); 
                table2.AddCell(cell2);

                cell2 = new PdfPCell(parrafo1);
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_LEFT;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.PaddingLeft = 10;
                cell2.PaddingRight = 10; 
                cell2.FixedHeight = 25;
                table2.AddCell(cell2);

                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.BackgroundColor = new iTextSharp.text.BaseColor(R, G, B); 
                table2.AddCell(cell2);


                //fila 5
                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.BackgroundColor = new iTextSharp.text.BaseColor(R, G, B); 
                table2.AddCell(cell2);

                cell2 = new PdfPCell(parrafo2);
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell2.PaddingLeft = 10;
                cell2.PaddingRight = 10; 
                cell2.FixedHeight = 25;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                table2.AddCell(cell2);

                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.BackgroundColor = new iTextSharp.text.BaseColor(R, G, B); 
                table2.AddCell(cell2);


                //fila 6
                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.BackgroundColor = new iTextSharp.text.BaseColor(R, G, B); 
                table2.AddCell(cell2);

                cell2 = new PdfPCell(parrafo3);
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.PaddingLeft = 10;
                cell2.PaddingRight = 10; 
                cell2.FixedHeight = 25;
                table2.AddCell(cell2);

                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.BackgroundColor = new iTextSharp.text.BaseColor(R, G, B); 
                table2.AddCell(cell2);


                //fila 7
                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.BackgroundColor = new iTextSharp.text.BaseColor(R, G, B); 
                table2.AddCell(cell2);

                cell2 = new PdfPCell(parrafo4);
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.PaddingLeft = 10;
                cell2.PaddingRight = 10;
                cell2.FixedHeight = 65;
                table2.AddCell(cell2);

                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.BackgroundColor = new iTextSharp.text.BaseColor(R, G, B); 
                table2.AddCell(cell2);


                //fila 8
                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.BackgroundColor = new iTextSharp.text.BaseColor(R, G, B);
                table2.AddCell(cell2);

                cell2 = new PdfPCell(parrafo5);
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.PaddingLeft = 10;
                cell2.PaddingRight = 10;
                cell2.FixedHeight = 50;
                table2.AddCell(cell2);

                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.BackgroundColor = new iTextSharp.text.BaseColor(R, G, B);
                table2.AddCell(cell2);


                //fila 9
                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.BackgroundColor = new iTextSharp.text.BaseColor(R, G, B);
                table2.AddCell(cell2);

                cell2 = new PdfPCell(tableBene);
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.PaddingLeft = 10;
                cell2.PaddingRight = 10;
                cell2.FixedHeight = 190;
                table2.AddCell(cell2);

                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.BackgroundColor = new iTextSharp.text.BaseColor(R, G, B);
                table2.AddCell(cell2);

                //fila 10
                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.BackgroundColor = new iTextSharp.text.BaseColor(R, G, B);
                table2.AddCell(cell2);

                cell2 = new PdfPCell(tableTotal);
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
                cell2.BackgroundColor = new iTextSharp.text.BaseColor(R, G, B);
                table2.AddCell(cell2);


                //fila 11
                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.BackgroundColor = new iTextSharp.text.BaseColor(R, G, B);
                table2.AddCell(cell2);

                cell2 = new PdfPCell(parrafo6);
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_LEFT;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.PaddingLeft = 10;
                cell2.PaddingRight = 10;
                cell2.FixedHeight = 40;
                table2.AddCell(cell2);

                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.BackgroundColor = new iTextSharp.text.BaseColor(R, G, B);
                table2.AddCell(cell2);


                //fila 12
                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.BackgroundColor = new iTextSharp.text.BaseColor(R, G, B);
                table2.AddCell(cell2);

                cell2 = new PdfPCell(parrafo7);
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.PaddingLeft = 10;
                cell2.PaddingRight = 10;
                cell2.FixedHeight = 30;
                table2.AddCell(cell2);

                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.BackgroundColor = new iTextSharp.text.BaseColor(R, G, B);
                table2.AddCell(cell2);


                //fila 13
                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.BackgroundColor = new iTextSharp.text.BaseColor(R, G, B);
                table2.AddCell(cell2);

                cell2 = new PdfPCell(tableFinal);
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_LEFT;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.PaddingLeft = 10;
                cell2.PaddingRight = 10;
                cell2.FixedHeight = 165;
                table2.AddCell(cell2);

                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.BackgroundColor = new iTextSharp.text.BaseColor(R, G, B);
                table2.AddCell(cell2);
               

                //fila 14
                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.BackgroundColor = new iTextSharp.text.BaseColor(R, G, B);
                table2.AddCell(cell2);

                cell2 = new PdfPCell(parrafo8);
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.PaddingLeft = 10;
                cell2.PaddingRight = 10;
                cell2.FixedHeight = 20;
                table2.AddCell(cell2);

                cell2 = new PdfPCell();
                cell2.Border = PdfPCell.NO_BORDER;
                cell2.HorizontalAlignment = Element.ALIGN_CENTER;
                cell2.VerticalAlignment = Element.ALIGN_CENTER;
                cell2.BackgroundColor = new iTextSharp.text.BaseColor(R, G, B);
                table2.AddCell(cell2);

                

                document.Add(table2);

                ////TABLA 3////
                float[] columnWidths3 = { 0.4f, 12, 0.4f };
                PdfPTable table3 = new PdfPTable(columnWidths3);
                table3.WidthPercentage = 110;
                table3.DefaultCell.UseAscender = true;
                table3.DefaultCell.UseDescender = true;                


                PdfPCell cell3 = new PdfPCell();
                cell3 = new PdfPCell();
                cell3.Border = PdfPCell.NO_BORDER;
                cell3.HorizontalAlignment = Element.ALIGN_CENTER;
                cell3.VerticalAlignment = Element.ALIGN_CENTER;
                cell3.BackgroundColor = new iTextSharp.text.BaseColor(R, G, B);
                cell3.FixedHeight = 20;
                table3.AddCell(cell3);

                cell3 = new PdfPCell();
                cell3.Border = PdfPCell.NO_BORDER;
                cell3.HorizontalAlignment = Element.ALIGN_CENTER;
                cell3.VerticalAlignment = Element.ALIGN_CENTER;
                cell3.BackgroundColor = new iTextSharp.text.BaseColor(R, G, B);
                cell3.FixedHeight = 20;
                table3.AddCell(cell3);

                cell3 = new PdfPCell();
                cell3.Border = PdfPCell.NO_BORDER;
                cell3.HorizontalAlignment = Element.ALIGN_CENTER;
                cell3.VerticalAlignment = Element.ALIGN_CENTER;
                cell3.BackgroundColor = new iTextSharp.text.BaseColor(R, G, B);
                cell3.FixedHeight = 20;
                table3.AddCell(cell3);

                document.Add(table3);

                document.Close();

            }
            catch (Exception ex)
            {
                if (document != null)
                    document.Close();
            }

            return arrayOutputStream_o;
        }


        public class RoundRectangle : IPdfPCellEvent
        {
            public void CellLayout(
              PdfPCell cell, Rectangle rect, PdfContentByte[] canvas
            )
            {
                PdfContentByte cb = canvas[PdfPTable.LINECANVAS];
                cb.RoundRectangle(
                  rect.Left,
                  rect.Bottom,
                  rect.Width,
                  rect.Height,
                  8 // change to adjust how "round" corner is displayed
                );
                cb.SetLineWidth(1f);
                cb.SetCMYKColorStrokeF(0f, 0f, 0f, 1f);
                cb.Stroke();
            }
        }
             
        
        private string getMesNombre(string fecha)
        {                        
            fecha = fecha.Substring(3,2);
            string mes ="";
            switch (fecha)
            {
                case "01":
                    mes =   "Enero";
                    break;
                case "02":
                    mes = "Febrero";
                    break;
                case "03":
                    mes ="Marzo";
                    break;
                case "04":    
                    mes = "Abril";
                    break;
                case "05":
                    mes = "Mayo";
                    break;
                case "06":
                    mes = "Junio";
                    break;
                case "07":
                    mes = "Julio";
                    break;
                case "08":
                    mes = "Agosto";
                    break;
                case "09":
                    mes ="Septiembre";
                    break;
                case "10":
                    mes =  "Octubre";
                    break;
                case "11":
                    mes = "Noviembre";
                    break;
                case"12":
                    mes = "Diciembre";
                    break;
            };

            return mes;
        }

    }
}