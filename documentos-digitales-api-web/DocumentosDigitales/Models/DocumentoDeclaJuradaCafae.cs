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
    public class DocumentoDeclaJuradaCafae
    {
        public MemoryStream crearDeclaJurada(CreditoEntity entity, bool firma_digital)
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

                Font font_titulo_36 = FontFactory.GetFont(BaseFont.HELVETICA, 36F, Font.BOLD);
                Font font_titulo = FontFactory.GetFont(BaseFont.HELVETICA, 12F, Font.BOLD);
                Font font_texto = FontFactory.GetFont(BaseFont.HELVETICA, 10F, Font.NORMAL);
                Font font_texto_bold = FontFactory.GetFont(BaseFont.HELVETICA, 10F, Font.BOLD);
                Font font_texto_bold_9 = FontFactory.GetFont(BaseFont.HELVETICA, 9F, Font.BOLD);
                Font font_texto_9 = FontFactory.GetFont(BaseFont.HELVETICA, 9F, Font.NORMAL);
                Font font_texto_bold_8 = FontFactory.GetFont(BaseFont.HELVETICA, 8F, Font.BOLD);
                Font font_texto_8 = FontFactory.GetFont(BaseFont.HELVETICA, 8F, Font.NORMAL);
                Font font_texto_10 = FontFactory.GetFont(BaseFont.HELVETICA, 10F, Font.NORMAL);


                string texto = "";

                string anio = DateTime.Now.Year.ToString();
                string mes = (DateTime.Now).ToString("MM");
                string dia = DateTime.Now.ToString("dd");

              
                //titulo
                float[] columnWidthsT = { 10f };
                PdfPTable tableT = new PdfPTable(columnWidthsT);
                tableT.WidthPercentage = 100f;
                tableT.DefaultCell.UseAscender = true;
                tableT.DefaultCell.UseDescender = true;
                tableT.SpacingBefore = 25;

                PdfPCell cell = new PdfPCell(new Phrase("CAFAE-SE", font_titulo_36));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                tableT.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", font_titulo));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                tableT.AddCell(cell);

                cell = new PdfPCell(new Phrase("Comité de Administración de Fondos de Asistencia y Estímulos de los Trabajadores del Sector Educación", font_texto_8));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                tableT.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", font_titulo));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                tableT.AddCell(cell);

                cell = new PdfPCell(new Phrase("DECLARACIÓN JURADA", font_titulo));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                tableT.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", font_titulo));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                tableT.AddCell(cell);

                cell = new PdfPCell(new Phrase("Datos del solicitante:", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                tableT.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", font_titulo));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                tableT.AddCell(cell);


                texto = "Yo, "+entity.ASOAPENOM + ", identificado(a) con DNI N° "+entity.ASODNI+", Código Modular N° "+entity.ASOCODMOD+", Telf. N° "+entity.ASOTELF1 + ", Domicilio legal en "+entity.ASODIR+" Distrito: "+entity.DISTRITO+" Provincia: "+entity.PROVINCIA+" Departamento: "+entity.DEPARTAMENTO+"\nDeclaro conocer que, a Ia suscripción del presente documento, el ";
                Paragraph parrafo = new Paragraph(texto, font_texto);
                parrafo.Add(new Chunk("CAFAE-SE ", font_texto_bold));
                parrafo.Add(new Chunk("mantiene un convenio vigente con la ", font_texto));
                parrafo.Add(new Chunk("Derrama Magisterial ", font_texto_bold));
                parrafo.Add(new Chunk("por el cual me he visto beneficiado con un préstamo dinerario y que, además, el ", font_texto));
                parrafo.Add(new Chunk("CAFAE-SE ", font_texto_bold));
                parrafo.Add(new Chunk("es el fiador solidario en este. Por lo que ante cualquier incumplimiento en las cuotas del crédito que me fue otorgado en virtud del mencionado convenio a través de la Derrama Magisterial, las cuales fueron pagadas y canceladas por el ", font_texto));
                parrafo.Add(new Chunk("CAFAE-SE ", font_texto_bold));
                parrafo.Add(new Chunk("a ", font_texto));
                parrafo.Add(new Chunk("Derrama Magisterial", font_texto_bold));
                parrafo.Add(new Chunk(", el acreedor será el ", font_texto));
                parrafo.Add(new Chunk("CAFAE-SE ", font_texto_bold));
                parrafo.Add(new Chunk("con quien tendré la responsabilidad de cumplir la obligación de los pagos pendientes en calidad de deudor. Ante cualquier incumplimiento de mi parte, los efectos de cobranzas tendrán sustento en los artículos 1260°, 1261°, 1262°, 1889°, 1890° y1891° del código Civil Peruano, así como en aquellos que se vinculen a la omisión de obligación de pago.", font_texto));
                parrafo.Alignment = Element.ALIGN_JUSTIFIED;

                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.SetLeading(12, 0);
                tableT.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                tableT.AddCell(cell);

                texto = "Además, en el supuesto de que no se pueda efectuar el pago directo, autorizo de forma irrevocable y anticipada al _____________________________________ y/o a cualquier entidad del Estado y/o unidades ejecutoras al cual pertenezca, ONP o AFP de ser el caso, a realizar el descuento conforme a la reprogramación de las cuotas impagas establecidas por LA INSTITUCIÓN, en forma automática, con cargo a mi remuneración, haber, beneficio social, liberalidad, ingreso y/o cualquier otro concepto, aceptando cualquier incremento en el descuento para cumplir con el pago total de la(s) cuota(s) vencidas hasta la cancelación total de la(s) misma(s) y de cualquier otra deuda que mantuviera pendiente con LA INSTITUCIÓN.";
               
                cell = new PdfPCell(new Phrase(texto,font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.SetLeading(12, 0);
                tableT.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ",font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                tableT.AddCell(cell);

               
                texto = "Declaro BAJO JURAMENTO ante el COMITÉ DE ADMINISTRACIÓN DE FONDOS DE ASISTENCIA Y ESTÍMULOS DE LOS TRABAJADORES DEL SECTOR EDUCACIÓN, CAFAE-SE, con RUC N° 20155611147, tener pleno conocimiento de las consecuencias civiles y/o penales que acarrearía la falsedad de los datos consignados en el presente documento, señalado que todos los datos en el mismo son correctos y completos, y que esta declaración se ha realizado sin omitir o falsear dato alguno que deba contener, siendo fiel expresión de la verdad, por lo que cumplo con firmarlo en señal de conformidad.";

                cell = new PdfPCell(new Phrase(texto, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.SetLeading(12, 0);
                tableT.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.FixedHeight = 100;
                tableT.AddCell(cell);


               
                document.Add(tableT);
              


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

                    cell = new PdfPCell(new Phrase(ObjectUtil.GetStringOrEmpty(entity.ASOAPEPAT + " " + entity.ASOAPEMAT + " " + entity.ASOAPENOM), font_texto));
                    cell.Border = PdfPCell.NO_BORDER;             
                    cell.BorderWidthLeft = 1f;
                    table_imagen.AddCell(cell);

                    cell = new PdfPCell(new Phrase("DNI : " + entity.ASODNI, font_texto));
                    cell.Border = PdfPCell.NO_BORDER;               
                    cell.BorderWidthLeft = 1f;
                    table_imagen.AddCell(cell);

                    cell = new PdfPCell(new Phrase(entity.TOKEN, font_texto));
                    cell.Border = PdfPCell.NO_BORDER;             
                    cell.BorderWidthLeft = 1f;
                    table_imagen.AddCell(cell);

                    
                    cell = new PdfPCell(new Phrase(entity.FECREG_FIRMA_BIO, font_texto));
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

                    cell = new PdfPCell(new Phrase("FIRMA DEL QUE AUTORIZA", font_texto));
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
                    //tabla para agregar la firma y huella digital
                    float[] columnWidthsM = { 6, 4, 0.8f, 2.5f };
                    tableM = new PdfPTable(columnWidthsM);
                    tableM.WidthPercentage = 100;
                    tableM.DefaultCell.UseAscender = true;
                    tableM.DefaultCell.UseDescender = true;
                    tableM.SpacingBefore = 1;
                    tableM.SpacingAfter = 1;

                    cell = new PdfPCell(new Phrase(" ",font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    cell.FixedHeight = 60;
                    tableM.AddCell(cell);

                    cell = new PdfPCell(new Phrase(" ", font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    tableM.AddCell(cell);

                    cell = new PdfPCell(new Phrase("", font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    tableM.AddCell(cell);

                    cell = new PdfPCell(new Phrase(" ", font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.Rowspan = 3;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.FixedHeight = 90;
                    tableM.AddCell(cell);
                    


                    cell = new PdfPCell(new Phrase(" ", font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    tableM.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Firma del Trabajador", font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    cell.CellEvent = new CustomBorder(null, null, solid, null);
                    tableM.AddCell(cell);

                    cell = new PdfPCell(new Phrase(" ", font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    tableM.AddCell(cell);



                    cell = new PdfPCell(new Phrase(" ", font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    tableM.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Fecha: " + dia + "/" + mes + "/" + anio, font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    tableM.AddCell(cell);

                    cell = new PdfPCell(new Phrase(" ", font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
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