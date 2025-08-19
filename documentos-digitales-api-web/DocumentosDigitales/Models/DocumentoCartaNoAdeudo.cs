using iTextSharp.text;
using iTextSharp.text.pdf;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class DocumentoCartaNoAdeudo
    {
        public MemoryStream crearCartaNoAdeudoPdf(RequestConstancia entity)
        {
            MemoryStream arrayOutputStream_o = new MemoryStream();
            Document document = new Document(PageSize.A4);
            try
            {

                LineDash solid = new SolidLine();
                solid.setLineaWidth(0.5f);

                PdfWriter writer = PdfWriter.GetInstance(document, arrayOutputStream_o);
                document.SetMargins(65, 65, 20, 20);
                document.Open();

                int R = 11;
                int G = 121;
                int B = 197;

                Font font_titulo = FontFactory.GetFont(BaseFont.HELVETICA, 15F, Font.BOLD);
                Font font_texto = FontFactory.GetFont(BaseFont.HELVETICA, 11F, Font.NORMAL);
                Font font_texto_bold = FontFactory.GetFont(BaseFont.HELVETICA, 11F, Font.BOLD);
                Font font_texto_bold_9 = FontFactory.GetFont(BaseFont.HELVETICA, 9F, Font.BOLD);
                Font font_texto_9 = FontFactory.GetFont(BaseFont.HELVETICA, 9F, Font.NORMAL);
                Font font_texto_bold_8 = FontFactory.GetFont(BaseFont.HELVETICA, 8, Font.BOLD);
                Font font_texto_8 = FontFactory.GetFont(BaseFont.HELVETICA, 8F, Font.NORMAL);
                Font font_texto_7 = FontFactory.GetFont(BaseFont.HELVETICA, 7F, Font.NORMAL);
                Font font_texto_8_bold_color = FontFactory.GetFont(BaseFont.HELVETICA, 8F, Font.BOLD, new iTextSharp.text.BaseColor(R, G, B));
                Font font_texto_7_bold = FontFactory.GetFont(BaseFont.HELVETICA, 7F, Font.BOLD);
                Font font_texto_9_white = FontFactory.GetFont(BaseFont.HELVETICA, 9F, Font.NORMAL);
                Font font_texto_10 = FontFactory.GetFont(BaseFont.HELVETICA, 10F, Font.NORMAL);
                Font font_small_bold = FontFactory.GetFont(BaseFont.HELVETICA, 5, Font.BOLD);


                string texto = "";
                string texto2 = "";
                string texto3 = "";
                string texto4 = "";


                //logo
                string thisApp = HttpContext.Current.Request.PhysicalApplicationPath.ToString();
                Image imgLogo = Image.GetInstance(thisApp + "/img/logodm.png");
                imgLogo.ScaleToFit(220, 45);

                float[] columnWidthsLogo = { 10f };
                PdfPTable tableLogo = new PdfPTable(columnWidthsLogo);
                tableLogo.WidthPercentage = 99f;
                tableLogo.DefaultCell.UseAscender = true;
                tableLogo.DefaultCell.UseDescender = true;
                tableLogo.SpacingAfter = 30;

                PdfPCell cell = new PdfPCell(imgLogo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);                
                tableLogo.AddCell(cell);

                document.Add(tableLogo);

                //fecha
                string anio = DateTime.Now.Year.ToString();
                string mes = getMesSiguienteNombre(DateTime.Now);
                string dia = DateTime.Now.Day.ToString("00");
                string hora = DateTime.Now.ToString("HH:mm:ss");
                
                Paragraph parrafo = new Paragraph("Jesús María, " + dia + "  de " + mes + " del " + anio, font_texto);
                parrafo.Alignment = Element.ALIGN_RIGHT;
                parrafo.SpacingAfter = 35;

                document.Add(parrafo);

                //titulo
                float[] columnWidthsT = { 10f };
                PdfPTable tableT = new PdfPTable(columnWidthsT);
                tableT.WidthPercentage = 80f;
                tableT.DefaultCell.UseAscender = true;
                tableT.DefaultCell.UseDescender = true;
                tableT.SpacingBefore = 5;
                tableT.SpacingAfter = 45;

                cell = new PdfPCell(new Phrase("CONSTANCIA DE NO ADEUDO", font_titulo));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);                
                tableT.AddCell(cell);

                document.Add(tableT);

                //cuerpo
                string articulo,palabra,vocal;
                if (entity.ASOSEXO != null && entity.ASOSEXO.Equals("M"))
                {
                    articulo = "el";
                    palabra = "del";
                    vocal = "o";
                }
                else
                {
                    articulo = "la";
                    palabra = "de la";
                    vocal = "a";
                }
                    
                texto = "La oficina de créditos de la Derrama Magisterial, deja constancia que "+articulo+" docente ";
                Paragraph parrafo2 = new Paragraph(texto, font_texto);
                parrafo2.Add(new Chunk(entity.ASOAPEPATDNI+" "+entity.ASOAPEMATDNI+" "+entity.ASONOMDNI, font_texto_bold));
                parrafo2.Add(new Chunk(" con DNI ", font_texto));
                parrafo2.Add(new Chunk(entity.ASODNI, font_texto_bold));
                parrafo2.Add(new Chunk(", ha cancelado el crédito mencionado líneas abajo; Por lo tanto, el pagaré suscrito a la fecha está cancelado.", font_texto));
                parrafo2.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo2.SpacingAfter = 50;
                document.Add(parrafo2);

                Paragraph parrafo3 = new Paragraph("CRÉDITO CONSUMO CONTRATADO N° ", font_texto);
                parrafo3.Add(new Chunk(entity.CREDID, font_texto_bold));
                parrafo3.Add(new Chunk(", de fecha ", font_texto));
                parrafo3.Add(new Chunk(entity.CREFOTORG, font_texto_bold));
                parrafo3.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo3.SpacingAfter = 50;
                document.Add(parrafo3);

                Paragraph parrafo4 = new Paragraph("Se expide el presente documento, a solicitud "+palabra+" interesad"+vocal+", para los fines que estime conveniente.", font_texto);
                parrafo4.Alignment = Element.ALIGN_LEFT;
                parrafo4.SpacingAfter = 30;
                document.Add(parrafo4);

                Paragraph parrafo5 = new Paragraph("Atentamente,", font_texto);
                parrafo5.Alignment = Element.ALIGN_LEFT;
                parrafo5.SpacingAfter = 50;
                document.Add(parrafo5);

                //firma responsable                
                Image imgFirma = Image.GetInstance(thisApp + "/img/firma.png");
                imgFirma.ScaleToFit(260, 460);

                float[] columnWidthsFirma = { 12f };
                PdfPTable tableFirma = new PdfPTable(columnWidthsFirma);
                tableFirma.WidthPercentage = 120f;
                tableFirma.DefaultCell.UseAscender = true;
                tableFirma.DefaultCell.UseDescender = true;
                tableFirma.SpacingAfter = 10;

                cell = new PdfPCell(imgFirma);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);                
                tableFirma.AddCell(cell);

                document.Add(tableFirma);


                Paragraph parrafo6 = new Paragraph("Constancia N° "+entity.NROCONSTANCIA, font_texto_bold_8);
                parrafo6.Alignment = Element.ALIGN_LEFT;
                parrafo6.SpacingAfter = 30;
                document.Add(parrafo6);

                //pie de pagina
                float[] columnWidthsDir = { 1 };
                PdfPTable tableDir = new PdfPTable(columnWidthsDir);
                tableDir.DefaultCell.UseAscender = true;
                tableDir.DefaultCell.UseDescender = true;

                cell = new PdfPCell(new Phrase("Av. Gregorio Escobedo 598, Jesús María, Lima 11 - Perú", font_texto_bold_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);                
                tableDir.AddCell(cell);

                cell = new PdfPCell(new Phrase("Tf. (01) 219 0200", font_texto_bold_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);                
                tableDir.AddCell(cell);

                cell = new PdfPCell(new Phrase("www.derrama.org.pe", font_texto_8_bold_color));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);                
                tableDir.AddCell(cell);


                float[] columnWidthsPie = { 1, 0.1f, 1 };
                PdfPTable tablePie = new PdfPTable(columnWidthsPie);
                tablePie.WidthPercentage = 100f;
                tablePie.DefaultCell.UseAscender = true;
                tablePie.DefaultCell.UseDescender = true;

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);                
                tablePie.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tablePie.AddCell(cell);

                cell = new PdfPCell(tableDir);
                cell.Border = PdfPCell.NO_BORDER;
                cell.BorderColorTop = new BaseColor(R, G, B);
                cell.BorderWidthTop = 1f;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);                
                tablePie.AddCell(cell);

                document.Add(tablePie);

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

        private string getMesSiguienteNombre(DateTime fecha)
        {
           string mes = "";
            switch (fecha.Month)
            {
                case 1:
                    mes =   "Enero";
                    break;
                case 2:
                    mes = "Febrero";
                    break;
                case 3:
                    mes ="Marzo";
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
                    mes ="Septiembre";
                    break;
                case 10:
                    mes =  "Octubre";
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

        private string getMesNombre(string mes)
        {                      

            switch (mes)
            {
                case "01":
                    mes = "Enero";
                    break;
                case "02":
                    mes = "Febrero";
                    break;
                case "03":
                    mes = "Marzo";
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
                    mes = "Septiembre";
                    break;
                case "10":
                    mes = "Octubre";
                    break;
                case "11":
                    mes = "Noviembre";
                    break;
                case "12":
                    mes = "Diciembre";
                    break;
            };

            return mes;
        }
    }
}