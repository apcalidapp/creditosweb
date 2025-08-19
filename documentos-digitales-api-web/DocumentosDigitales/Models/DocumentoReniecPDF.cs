using iTextSharp.text;
using iTextSharp.text.pdf;
using System;
using System.IO;
using System.Linq;
using System.Web;
using System.Xml.Linq;

namespace DocumentosDigitales.Models
{
    public class DocumentoReniecPDF
    {
        public MemoryStream crearConsultaReniecPdf(ParamReniec param)
        {
            MemoryStream arrayOutputStream_o = new MemoryStream(); 
            Document document = new Document(PageSize.A4);
            try
            {
                document.SetMargins(20, 20, 20, 20);
                PdfWriter writer = PdfWriter.GetInstance(document, arrayOutputStream_o);
                HeaderPAPageEvent pageEvent = new HeaderPAPageEvent();
                writer.PageEvent = pageEvent;
                document.Open();


                Font font_titulo = FontFactory.GetFont("Helvetica", 14F, Font.BOLD);
                Font font_texto = FontFactory.GetFont("Helvetica", 10F, Font.NORMAL);
                Font font_texto_bold = FontFactory.GetFont("Helvetica", 10F, Font.BOLD);
                Font font_texto_bold_italic = FontFactory.GetFont("Helvetica-Bold", 12F, Font.ITALIC);

                Font font_texto_9 = FontFactory.GetFont("Helvetica", 9F, Font.NORMAL);
                Font font_texto_9_bold = FontFactory.GetFont("Helvetica", 9F, Font.BOLD);
                Font font_texto_firma_negrita = FontFactory.GetFont("Helvetica", 7F, Font.BOLD);

                //tabla de datos
                float[] columnWidthDatos = { 4.5f, 7.5f };
                PdfPTable table_datos = new PdfPTable(columnWidthDatos);
                table_datos.WidthPercentage = 100;
                table_datos.DefaultCell.UseAscender = true;
                table_datos.DefaultCell.UseDescender = true;
                table_datos.SpacingAfter = 5;
                table_datos.SpacingBefore = 10;

                PdfPCell cell = new PdfPCell(new Phrase("Datos Personales", font_texto_bold_italic));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.Colspan = 2;
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", font_texto_bold_italic));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.Colspan = 2;
                cell.FixedHeight = 5;
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("D.N.I", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(225, 226, 228);
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(param.ASODNI, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(225, 226, 228);
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Apellido Paterno", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(param.APEPAT, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Apellido Materno", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(225, 226, 228);
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(param.APEMAT, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(225, 226, 228);
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Nombres", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(param.NOMBRE, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Nombre de Casada", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(225, 226, 228);
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(param.APECAS, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(225, 226, 228);
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Nombre del Padre", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(param.NOMPAD, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Nombre de la Madre", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(225, 226, 228);
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(param.NOMMAD, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(225, 226, 228);
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Estado Civil", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(param.ESTCIV, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Estatura", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(225, 226, 228);
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(param.ESTATURA, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(225, 226, 228);
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Sexo", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(param.SEXO, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Tipo documento alterno", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(225, 226, 228);
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(param.DESDOCSUS, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(225, 226, 228);
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Número documento alterno", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(param.NUMDOCSUS, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Fecha inscripción", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(225, 226, 228);
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(param.FECINS, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(225, 226, 228);
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Fecha emisión del documento", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(param.FECEMIDOC, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Fecha expiración del documento", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(225, 226, 228);
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(param.FECEXP, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(225, 226, 228);
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Fecha de nacimiento", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(param.FECNAC, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Lugar de nacimiento", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(225, 226, 228);
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(param.LUGNAC, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(225, 226, 228);
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Constancia de votación", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(param.FLACONVOT, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Grado de instrucción", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(225, 226, 228);
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(param.GRAINS, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(225, 226, 228);
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Restricciones", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(param.RESTRICCIONES, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Fecha de Fallecimiento", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(225, 226, 228);
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(param.FECFALLEC, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(225, 226, 228);
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.Colspan = 2;
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.Colspan = 2;
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Datos de Domicilio", font_texto_bold_italic));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.Colspan = 2;
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", font_texto_bold_italic));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.Colspan = 2;
                cell.FixedHeight = 5;
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Ubigeo", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(225, 226, 228);
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(param.LUGDOM, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(225, 226, 228);
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Prefijo Urbanización", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(param.PREDESURBAN, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Urbanización", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(225, 226, 228);
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(param.DESURBAN, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(225, 226, 228);
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Prefijo Dirección", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(param.PREDESDIRECC, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Dirección", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(225, 226, 228);
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(param.DESDIRECC, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(225, 226, 228);
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Número", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(param.NUMDIRECC, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Etapa", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(225, 226, 228);
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(param.DESETAPA, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(225, 226, 228);
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Prefijo Bloque", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(param.PREDESBLOCK, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Bloque", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(225, 226, 228);
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(param.DESBLOCK, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(225, 226, 228);
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Prefijo Interior", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(param.PREDESINTER, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Interior", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(225, 226, 228);
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(param.DESINTER, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(225, 226, 228);
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Manzana", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(param.DESMANZA, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Lote", font_texto_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(225, 226, 228);
                table_datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(param.DESLOTE, font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.BackgroundColor = new BaseColor(225, 226, 228);
                table_datos.AddCell(cell);


                //tabla foto 
                float[] columnWidthFoto = { 1 };
                PdfPTable table_Foto = new PdfPTable(columnWidthFoto);
                table_Foto.WidthPercentage = 100;                
                table_Foto.DefaultCell.UseAscender = true;
                table_Foto.DefaultCell.UseDescender = true;
                table_Foto.SpacingBefore = 30;
                table_Foto.SpacingAfter = 5;


                byte[] foto = null;
                Image imgFoto = null;
                if (param.FOTO != null)
                {
                    foto = Convert.FromBase64String(param.FOTO);
                    imgFoto = Image.GetInstance(foto);
                    imgFoto.ScaleToFit(140, 190);
                }

                byte[] firma = null;
                Image imgFirma = null;
                if (param.FIRMA != null)
                {
                    firma = Convert.FromBase64String(param.FIRMA);
                    imgFirma = Image.GetInstance(firma);
                    imgFirma.ScaleToFit(124, 60);
                }
                if (imgFoto != null) {
                    cell = new PdfPCell(imgFoto);
                }
                else
                {
                    cell = new PdfPCell();
                }
                
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table_Foto.AddCell(cell);

                if (imgFirma != null)
                {
                    cell = new PdfPCell(imgFirma);
                }
                else {
                    cell = new PdfPCell();
                }
                
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table_Foto.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", font_texto_9_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table_Foto.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", font_texto_9_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table_Foto.AddCell(cell);

                cell = new PdfPCell(new Phrase("Última actualización", font_texto_9_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table_Foto.AddCell(cell);

                cell = new PdfPCell(new Phrase(param.FECACT, font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table_Foto.AddCell(cell);

                cell = new PdfPCell(new Phrase(" ", font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table_Foto.AddCell(cell);

                cell = new PdfPCell(new Phrase("Usuario que actualizó", font_texto_9_bold));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table_Foto.AddCell(cell);

                cell = new PdfPCell(new Paragraph(param.USUACT, font_texto_9));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table_Foto.AddCell(cell);


                //tabla principal 
                float[] columnWidthGeneral = { 8.7f, 0.2f, 3 };
                PdfPTable table_general = new PdfPTable(columnWidthGeneral);
                table_general.WidthPercentage = 100;
                table_general.DefaultCell.UseAscender = true;
                table_general.DefaultCell.UseDescender = true;
                table_general.SpacingAfter = 5;


                cell = new PdfPCell(table_datos);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;                
                table_general.AddCell(cell);

                cell = new PdfPCell(new Phrase("", font_texto));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                table_general.AddCell(cell);

                cell = new PdfPCell(table_Foto);
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                table_general.AddCell(cell);



                document.Add(table_general);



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