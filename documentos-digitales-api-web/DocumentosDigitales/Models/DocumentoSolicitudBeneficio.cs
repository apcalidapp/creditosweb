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
    public class DocumentoSolicitudBeneficio
    {
        readonly log4net.ILog log = log4net.LogManager.GetLogger(
            System.Reflection.MethodBase.GetCurrentMethod().DeclaringType
        );
        public MemoryStream crearSolicitudBeneficioPdf(SolicitudBeneficioEntity entity, bool firma_digital)
        {
            MemoryStream arrayOutputStream_o = new MemoryStream();
            Document document = new Document(PageSize.A4);
            try
            {

                LineDash solid = new SolidLine();
                solid.setLineaWidth(0.5f);

                LineDash solid_marco = new SolidLine();
                solid_marco.setLineaWidth(8);
                solid_marco.setColor(11, 121, 197);

                document.SetMargins(40, 40, 20, 20);
                PdfWriter writer = PdfWriter.GetInstance(document, arrayOutputStream_o);
                document.Open();

                int R = 11;
                int G = 121;
                int B = 197;

                Font font_titulo = FontFactory.GetFont(BaseFont.HELVETICA, 12F, Font.BOLD);
                Font font_texto = FontFactory.GetFont(BaseFont.HELVETICA, 11F, Font.NORMAL);
                Font font_texto_bold = FontFactory.GetFont(BaseFont.HELVETICA, 11F, Font.BOLD);
                Font font_texto_bold_9 = FontFactory.GetFont(BaseFont.HELVETICA, 9F, Font.BOLD);
                Font font_texto_9 = FontFactory.GetFont(BaseFont.HELVETICA, 9F, Font.NORMAL);
                Font font_texto_bold_8 = FontFactory.GetFont(BaseFont.HELVETICA, 8, Font.BOLD);
                Font font_texto_8 = FontFactory.GetFont(BaseFont.HELVETICA, 8F, Font.NORMAL);
                Font font_texto_9_white = FontFactory.GetFont(BaseFont.HELVETICA, 9F, BaseColor.WHITE);
                Font font_texto_10 = FontFactory.GetFont(BaseFont.HELVETICA, 10F, Font.NORMAL);
                Font font_small_bold = FontFactory.GetFont(BaseFont.HELVETICA, 5, Font.BOLD);


                string texto = "";
                string texto2 = "";

                //logo
                string thisApp = HttpContext.Current.Request.PhysicalApplicationPath.ToString();
                Image imgLogo = Image.GetInstance(thisApp + "/img/logodm.png");
                imgLogo.ScaleToFit(160, 22);

                //fecha
                string anio = entity.FECREG.Substring(6, 4);
                string mes = getMesNombre(entity.FECREG);
                string dia = entity.FECREG.Substring(0, 2);


                float[] columnWidthsL = { 1 };
                PdfPTable table = new PdfPTable(columnWidthsL);
                table.WidthPercentage = 100;
                table.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;
                table.SpacingBefore = 10;

                PdfPCell cell = new PdfPCell(imgLogo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.FixedHeight = 20;
                table.AddCell(cell);

                string tipo = "";
                if (entity.TIPSOL.Equals("I"))
                    tipo = "POR INVALIDEZ";
                if (entity.TIPSOL.Equals("R"))
                    tipo = "POR RETIRO";

                cell = new PdfPCell(new Phrase("SOLICITUD DE BENEFICIO " + tipo, font_titulo));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.PaddingTop = 20;
                table.AddCell(cell);

                Paragraph parrafo = new Paragraph("\n Fecha: " + dia + " de " + mes + " del " + anio, font_texto);
                parrafo.Alignment = Element.ALIGN_RIGHT;
                cell = new PdfPCell(parrafo);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.PaddingTop = 15;
                table.AddCell(cell);

                Paragraph parrafo_1 = new Paragraph("Señor", font_texto_bold);
                Paragraph parrafo_2 = new Paragraph("Gerente General de Derrama Magisterial", font_texto);
                Paragraph parrafo_3 = new Paragraph("Presente.-", font_texto_bold);

                cell = new PdfPCell(parrafo_1);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.PaddingTop = 10;
                table.AddCell(cell);

                cell = new PdfPCell(parrafo_2);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table.AddCell(cell);

                cell = new PdfPCell(parrafo_3);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.PaddingTop = 10;
                table.AddCell(cell);

                string tipo2="";
                string tipo3 = "";
                if (entity.TIPSOL.Equals("I")) {
                    tipo2 = "invalidez permanente y total";
                    tipo3 = "por Invalidez";
                }
                if (entity.TIPSOL.Equals("R")) {
                    tipo2 = "por retiro";
                    tipo3 = "por Retiro";
                }
                //fecha de nombramiento
                string anio_nom = entity.ASOFRESNOM.Substring(6, 4);
                string mes_nom = getMesNombre(entity.ASOFRESNOM);
                string dia_nom = entity.ASOFRESNOM.Substring(0, 2);

                Paragraph parrafo_4 = new Paragraph("Yo ", font_texto);
                parrafo_4.Add(new Chunk(entity.ASOAPENOMDNI, font_texto_bold));
                parrafo_4.Add(new Chunk(" identificado(a) con DNI N° ", font_texto));
                parrafo_4.Add(new Chunk(entity.ASODNI, font_texto_bold));
                parrafo_4.Add(new Chunk(", con Código Modular N° ", font_texto));
                parrafo_4.Add(new Chunk(entity.ASOCODMOD, font_texto_bold));
                texto = " y con domicilio ";
                texto += "en "+entity.ASODIR+", del distrito de "+entity.DIST_DOM+", provincia ";
                texto += "de " + entity.PROV_DOM + ", departamento de " + entity.DPTO_DOM + ", con teléfono ";
                parrafo_4.Add(new Chunk(texto, font_texto));
                parrafo_4.Add(new Chunk(entity.CELULAR, font_texto_bold));
                parrafo_4.Add(new Chunk(", con correo electrónico ", font_texto));
                parrafo_4.Add(new Chunk(entity.CORREO, font_texto_bold)); 
                texto=", siendo cesado(a) "+ tipo2;
                if (entity.TIPOCANALCOD == 2) {
                    string anioCese = entity.ASOFRESCESE.Substring(6, 4);
                    string mesCese = getMesNombre(entity.ASOFRESCESE);
                    string diaCese = entity.ASOFRESCESE.Substring(0, 2);
                    texto += " con resolución N° " + entity.ASORESCESE + ", el día " + diaCese + " de " + mesCese + " de " + anioCese;
                }

                texto+=" en el centro educativo "+entity.NOMCENEDU+", del distrito ";
                texto+="de "+entity.DIST_LAB+", provincia de "+ entity.PROV_LAB+", departamento de "+entity.DPTO_LAB+", y habiendo sido ";
                texto += "nombrado(a) desde el "+ dia_nom+" de "+mes_nom+" de "+anio_nom+", según la Resolución de Nombramiento N° ";
                texto+= entity.ASORESNOM+", solicito a usted lo siguiente:";
                parrafo_4.Add(new Chunk(texto, font_texto));

                texto2 = "Que ordene el otorgamiento del Beneficio "+tipo3+" que me corresponde como asociado de la institución ";
                texto2 +="que usted dignamente dirige. Adjunto para ello todos los requisitos exigidos al dorso de esta solicitud.";
                Paragraph parrafo_5 = new Paragraph(texto2, font_texto);
                Paragraph parrafo_6 = new Paragraph("Asimismo, autorizo que el depósito de mi beneficio se realice a través de:", font_texto);

                cell = new PdfPCell(parrafo_4);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.PaddingTop = 20;
                cell.SetLeading(13, 0);
                table.AddCell(cell);

                cell = new PdfPCell(parrafo_5);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.PaddingTop = 5;
                cell.SetLeading(13, 0);
                table.AddCell(cell);

                cell = new PdfPCell(parrafo_6);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.PaddingTop = 5;
                cell.FixedHeight = 15;
                cell.SetLeading(13, 0);
                table.AddCell(cell);

                //tabla para la casilla de tipo de deposito
                float[] columnWidthsC = { 0.3f, 2.2f , 1 };
                PdfPTable tableCC = new PdfPTable(columnWidthsC);
                tableCC.WidthPercentage = 100;
                tableCC.DefaultCell.UseAscender = true;
                tableCC.DefaultCell.UseDescender = true;
                tableCC.SpacingBefore = 2;

                if (entity.TIPDESEID != null && entity.TIPDESEID.Equals("20")) //transferencia interbanacaria
                {
                    cell = new PdfPCell(new Phrase("X", font_texto_bold));
                }
                else
                {
                    cell = new PdfPCell();
                }
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tableCC.AddCell(cell);
                
                //cell = new PdfPCell(new Phrase("Mi Cuenta de Ahorros (haberes) del Banco de la Nación con Código de Cuenta Interbancaria (CCI)", font_texto));
                //cell.Border = PdfPCell.NO_BORDER;
                //cell.Colspan = 4;
                //cell.HorizontalAlignment = Element.ALIGN_LEFT;
                //cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                //tableCC.AddCell(cell);

                
                if (entity.TIPDESEID != null && entity.TIPDESEID.Equals("20")) //transferencia interbanacaria banco de la nacion
                {
                    Paragraph parrafo_tipo = new Paragraph("Mi Cuenta de Ahorros (haberes) del Banco de la Nación con Código de Cuenta Interbancaria (CCI):   ", font_texto);
                    parrafo_tipo.Add(new Chunk(entity.NROCTA, font_texto_bold));
                    cell = new PdfPCell(parrafo_tipo);
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.Colspan = 2;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    tableCC.AddCell(cell);
                }
                else
                {
                    cell = new PdfPCell(new Phrase("Mi Cuenta de Ahorros (haberes) del Banco de la Nación con Código de Cuenta Interbancaria (CCI) ", font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.Colspan = 2;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    tableCC.AddCell(cell);
                }

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.FixedHeight = 5;
                tableCC.AddCell(cell);
                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                tableCC.AddCell(cell);
                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                tableCC.AddCell(cell);


                if (entity.TIPDESEID != null && entity.TIPDESEID.Equals("16")) //cheque
                {
                    cell = new PdfPCell(new Phrase("X", font_texto_bold));
                }
                else
                {
                    cell = new PdfPCell();
                }  
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tableCC.AddCell(cell);

                cell = new PdfPCell(new Phrase("Cheque de Gerencia BCP (Orden de pago)", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                tableCC.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                tableCC.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.FixedHeight = 5;
                tableCC.AddCell(cell);
                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                tableCC.AddCell(cell);
                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                tableCC.AddCell(cell);

                if (entity.TIPDESEID != null && entity.TIPDESEID.Equals("22")) //cuenta bcp
                {
                    cell = new PdfPCell(new Phrase("X", font_texto_bold));
                }
                else
                {
                    cell = new PdfPCell();
                }
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                tableCC.AddCell(cell);

                cell = new PdfPCell(new Phrase("Cuenta de Ahorros del Banco de Crédito del Perú", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                tableCC.AddCell(cell);


                if (entity.TIPDESEID != null && entity.TIPDESEID.Equals("22")) //transferencia interbanacaria banco de la nacion
                {
                    cell = new PdfPCell(new Phrase((": " + entity.NROCTA), font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    tableCC.AddCell(cell);
                }
                else
                {
                    cell = new PdfPCell(new Phrase(" ", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    tableCC.AddCell(cell);
                }


                cell = new PdfPCell(tableCC);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                table.AddCell(cell);


                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                cell.FixedHeight = 5;
                tableCC.AddCell(cell);
                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                tableCC.AddCell(cell);
                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                tableCC.AddCell(cell);

                Paragraph parrafo_7 = new Paragraph("Atentamente,", font_texto);

                cell = new PdfPCell(parrafo_7);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.PaddingTop = 15;
                table.AddCell(cell);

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

                    cell = new PdfPCell(new Phrase("FIRMA ELECTRÓNICA", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, null, solid, null);                   
                    table_imagen.AddCell(cell);

                    cell = new PdfPCell(image);
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, solid, solid, solid);
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.Rowspan = 5;
                    cell.Padding = 2;
                    table_imagen.AddCell(cell);

                    cell = new PdfPCell(new Phrase(ObjectUtil.GetStringOrEmpty(entity.ASOAPEPAT + " " + entity.ASOAPEMAT + " " + entity.ASOAPENOM), font_texto_9));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, null, null, null);  
                    table_imagen.AddCell(cell);

                    cell = new PdfPCell(new Phrase("DNI : " + entity.ASODNI, font_texto_9));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, null, null, null);
                    table_imagen.AddCell(cell);

                    cell = new PdfPCell(new Phrase(entity.TOKEN, font_texto_9));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, null, null, null); 
                    table_imagen.AddCell(cell);

                    cell = new PdfPCell(new Phrase(entity.FECREG_FIRMA_BIO, font_texto_9));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, null, null, solid);                    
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


                    cell = new PdfPCell();
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.FixedHeight = 88;
                    tableH.AddCell(cell);

                    //tabla para agregar la firma y huella digital
                    float[] columnWidthsM = { 3.5f, 2, 0.5f, 5f };
                    tableM = new PdfPTable(columnWidthsM);
                    tableM.WidthPercentage = 100;
                    tableM.DefaultCell.UseAscender = true;
                    tableM.DefaultCell.UseDescender = true;
                    tableM.SpacingBefore = 1;
                    tableM.SpacingAfter = 1;


                    cell = new PdfPCell(new Phrase(" ", font_texto_9_white));
                    cell.Border = PdfPCell.NO_BORDER;
                    tableM.AddCell(cell);
                    
                    cell = new PdfPCell(tableH);
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.VerticalAlignment = Element.ALIGN_CENTER;
                    //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.FixedHeight = 90;
                    tableM.AddCell(cell);

                    cell = new PdfPCell(new Phrase(" ", font_texto_9_white));
                    cell.Border = PdfPCell.NO_BORDER;
                    tableM.AddCell(cell);

                    cell = new PdfPCell(new Phrase(" ", font_texto_9));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    cell.CellEvent = new CustomBorder(null, null, null, solid);
                    cell.FixedHeight = 90;
                    tableM.AddCell(cell);

                    cell = new PdfPCell(new Phrase(" ", font_texto_9_white));
                    cell.Border = PdfPCell.NO_BORDER;
                    tableM.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Huella Digital", font_texto_9_white));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.BackgroundColor = new iTextSharp.text.BaseColor(R, G, B);
                    cell.FixedHeight = 20;
                    tableM.AddCell(cell);


                    cell = new PdfPCell(new Phrase(" ", font_texto_9_white));
                    cell.Border = PdfPCell.NO_BORDER;
                    tableM.AddCell(cell);

                    cell = new PdfPCell(new Phrase("DNI N° " + entity.ASODNI, font_texto_9));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    //cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.FixedHeight = 20;
                    tableM.AddCell(cell);

                    cell = new PdfPCell(new Phrase(" ", font_texto_9_white));
                    cell.Border = PdfPCell.NO_BORDER;
                    tableM.AddCell(cell);

                    cell = new PdfPCell(new Phrase(" ", font_texto_9_white));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.FixedHeight = 10;
                    tableM.AddCell(cell);
                    table_final = tableM;

                    cell = new PdfPCell(new Phrase(" ", font_texto_9_white));
                    cell.Border = PdfPCell.NO_BORDER;
                    tableM.AddCell(cell);

                    cell = new PdfPCell(new Phrase("Firma", font_texto_10));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.FixedHeight = 20;
                    tableM.AddCell(cell);

                    table_final = tableM;
                }

                cell = new PdfPCell(table_final);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.PaddingTop = 50;
                table.AddCell(cell);

                Paragraph parrafo_8 = new Paragraph("DM-UPS-01-2023", font_texto_9);
                cell = new PdfPCell(parrafo_8);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.PaddingTop = 50;
                table.AddCell(cell);

                float[] columns = { 1 };
                PdfPTable tablex = new PdfPTable(columns);
                tablex.WidthPercentage = 100;
                tablex.DefaultCell.UseAscender = true;
                tablex.DefaultCell.UseDescender = true;

                cell = new PdfPCell(table);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.CellEvent = new CustomBorder(solid_marco, solid_marco, solid_marco, solid_marco);
                cell.FixedHeight = document.PageSize.Height - document.TopMargin - document.BottomMargin;
                cell.PaddingBottom = 10;
                cell.PaddingTop = 10;
                cell.PaddingLeft = 20;
                cell.PaddingRight = 20;
                tablex.AddCell(cell);

                document.Add(tablex);
                document.Close();

            }
            catch (Exception ex)
            {
                log.Error(ex.Message);
                if (document != null)
                    document.Close();
            }
            return arrayOutputStream_o;
        }
        private string getMesNombre(string fecha)
        {

            DateTime fechaDate = Convert.ToDateTime(fecha);
            
            string mes = "";


            switch (fechaDate.Month)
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