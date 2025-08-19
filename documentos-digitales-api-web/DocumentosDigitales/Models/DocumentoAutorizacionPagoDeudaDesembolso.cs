using iTextSharp.text;
using iTextSharp.text.pdf;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class DocumentoAutorizacionPagoDeudaDesembolso
    {

        public MemoryStream crear(CreditoEntity credito, List<CompraDeudaEntity> comprasDeuda, bool facial ) { 
        MemoryStream arrayOutputStream_o = new MemoryStream();
            Document document = new Document(PageSize.A4);

            String numero_credito = credito.CREDID;
            String importeCompraDeuda = "";
            try
            {
                decimal totalCompraDeuda = 0;
                foreach (CompraDeudaEntity c in comprasDeuda)
                {
                    totalCompraDeuda = totalCompraDeuda + c.MONTOENTIDAD.Value;
                }
                importeCompraDeuda = totalCompraDeuda.ToString("0,0.00", CultureInfo.InvariantCulture);

                LineDash solid = new SolidLine();
                solid.setLineaWidth(0.8f);

                document.SetMargins(50, 50, 20, 20);
                PdfWriter writer = PdfWriter.GetInstance(document, arrayOutputStream_o);
                HeaderPAPageEvent pageEvent = new HeaderPAPageEvent();
                writer.PageEvent = pageEvent;
                document.Open();

                Font font_titulo = FontFactory.GetFont("Helvetica", 14F, Font.BOLD);
                Font font_texto = FontFactory.GetFont("Helvetica", 12F, Font.NORMAL);
                Font font_tabla_titulo = FontFactory.GetFont("Helvetica", 10F, Font.BOLD, BaseColor.WHITE);
                Font font_texto_cursiva = FontFactory.GetFont("Helvetica", 12F, Font.ITALIC);
                Font font_detalle = FontFactory.GetFont("Helvetica", 10F, Font.NORMAL);
                Font font_leyenda = FontFactory.GetFont("Helvetica", 8F, Font.NORMAL);
                Font font_leyenda_cursiva = FontFactory.GetFont("Helvetica", 8F, Font.ITALIC);
                Font font_tabla_deuda = FontFactory.GetFont("Helvetica", 8F, Font.NORMAL);
                Font font_detalle_cursiva = FontFactory.GetFont("Helvetica", 10F, Font.ITALIC);
                Font font_texto_firma = FontFactory.GetFont("Helvetica", 7F, Font.NORMAL);
                Font font_texto_firma_negrita = FontFactory.GetFont("Helvetica", 7F, Font.BOLD);

                // TITULO
                Paragraph parrafo = new Paragraph();
                Chunk chunkTitulo = new Chunk("AUTORIZACIÓN DE PAGO DE DEUDAS Y DESEMBOLSO", font_titulo);
                chunkTitulo.SetUnderline(2, -3);
                parrafo.Add(chunkTitulo);
                parrafo.Alignment = Element.ALIGN_CENTER;
                parrafo.SpacingAfter = 30;
                parrafo.SpacingBefore = 20;
                document.Add(parrafo);

                // PRIMER PARRAFO
                parrafo = new Paragraph();
                parrafo.SpacingAfter = 40;
                parrafo.Alignment = Element.ALIGN_JUSTIFIED;

                Chunk c1 = new Chunk("Mediante la presente instruyo y autorizo en forma irrevocable a Derrama " +
                    "Magisterial, para que en mi nombre y representación y con cargo al monto del crédito N°" +
                    numero_credito + ", producto del ", font_texto);
                Chunk c2 = new Chunk("Convenio de Compra de Deuda ", font_texto_cursiva);
                Chunk c3 = new Chunk("suscrito con Derrama Magisterial, emita la/las órdenes de pago " +
                    "correspondientes a favor de la(s) entidad(es) del Sistema Financiero para la " +
                    "cancelación del pago de las deudas de créditos de consumo que mantengo en el " +
                    "mismo, según el detalle siguiente:", font_texto);
                
                parrafo.Add(c1);
                parrafo.Add(c2);
                parrafo.Add(c3);
                document.Add(parrafo);
                
                //TABLA
                PdfPTable table = new PdfPTable(1);
                table.TotalWidth = 500f;
                table.LockedWidth = true;
                
                Chunk ct1 = new Chunk("IMPORTE DE LA COMPRA DE DEUDA", font_tabla_titulo);
                PdfPCell cell1 = new PdfPCell(new Phrase(ct1));
                cell1.Padding = 5f;
                cell1.BackgroundColor = BaseColor.GRAY;

                Chunk ct3 = new Chunk("DATOS DE LAS DEUDAS A CANCELAR (*)", font_tabla_titulo);
                PdfPCell cell3 = new PdfPCell(new Phrase(ct3));
                cell3.Padding = 5f;
                cell3.BackgroundColor = BaseColor.GRAY;

                Chunk ct5 = new Chunk("DATOS PARA AGENDAMIENTO CON PROSEGUR (**)", font_tabla_titulo);
                PdfPCell cell5 = new PdfPCell(new Phrase(ct5));
                cell5.Padding = 5f;
                cell5.BackgroundColor = BaseColor.GRAY;

                Chunk ct7 = new Chunk("DATOS DE LA AGENCIA DE RECOJO DE CHEQUE(S) DE GERENCIA NO NEGOCIABLE(S) (***)", font_tabla_titulo);
                PdfPCell cell7 = new PdfPCell(new Phrase(ct7));
                cell7.Padding = 5f;
                cell7.BackgroundColor = BaseColor.GRAY;


                // CARGANDO LA TABLA
                table.AddCell(cell1);
                PdfPCell cell2 = new PdfPCell(getTableMontoOtorgado(importeCompraDeuda, font_detalle));
                cell2.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell2.Padding = 5f;
                table.AddCell(cell2);
                
                /* datos de las deudas a cancelar*/
                table.AddCell(cell3);
                PdfPTable tabledeudas = new PdfPTable(1);
                tabledeudas.DefaultCell.Border = Rectangle.NO_BORDER;
                tabledeudas.DefaultCell.PaddingTop = 7f;
                tabledeudas.DefaultCell.PaddingBottom = 7f;


                foreach(CompraDeudaEntity c in comprasDeuda){
                    string montoEntidad = "0.00";
                    string cuotaEntidad = "0.00";
                    if (c.MONTOENTIDAD != null) {
                        decimal val = c.MONTOENTIDAD.Value;
                        montoEntidad = val.ToString("0,0.00", CultureInfo.InvariantCulture);
                    }
                    if (c.CUOTAENTIDAD != null)
                    {
                        decimal val = c.CUOTAENTIDAD.Value;
                        cuotaEntidad = val.ToString("0,0.00", CultureInfo.InvariantCulture);
                    }
                    

                    tabledeudas.AddCell(getTableDeudas(c.ABRENTBAN,
                        montoEntidad,
                        cuotaEntidad, 
                        font_tabla_deuda));
                }

                /*tabledeudas.AddCell(getTableDeudas("INTERBANK", "1,500.00", "850.00", font_tabla_deuda));
                tabledeudas.AddCell(getTableDeudas("BBVA", "8,000.00", "1,235.65", font_tabla_deuda));*/
                table.AddCell(tabledeudas);

                /*datos para agenciamiento con prosegur*/
                table.AddCell(cell5);
                PdfPTable tableagenda = new PdfPTable(1);
                tableagenda.DefaultCell.PaddingTop = 7f;
                tableagenda.DefaultCell.PaddingBottom = 7f;
                tableagenda.DefaultCell.Border = Rectangle.NO_BORDER;

                foreach (CompraDeudaEntity c in comprasDeuda)
                {
                    if (c.TIPDESEIDCD.Equals("23"))
                    {
                        tableagenda.AddCell(getTableDatosAgendamiento(c.ABRENTBAN,
                        c.LUGARCITA, c.FECHACITA, c.HORACITA, font_tabla_deuda));
                    }
                        
                }
                /*
                tableagenda.AddCell(getTableDatosAgendamiento("INTERBANK", "Av. Jose Leal 598 - lince"
                    , "22/10/2021","14:45", font_tabla_deuda));
                */
                table.AddCell(tableagenda);

                PdfPTable tableRecojoCheque = new PdfPTable(1);
                tableRecojoCheque.DefaultCell.PaddingTop = 7f;
                tableRecojoCheque.DefaultCell.PaddingBottom = 7f;
                tableRecojoCheque.DefaultCell.Border = Rectangle.NO_BORDER;

                foreach (CompraDeudaEntity c in comprasDeuda)
                {
                    if (c.TIPDESEIDCD.Equals("24")) {
                        tableRecojoCheque.AddCell(getTableDatosRecojoCheques(c.NOMAGE, c.CODAGE, font_tabla_deuda));
                    }
                }
                
                table.AddCell(cell7);
                table.AddCell(tableRecojoCheque);


                document.Add(table);

                // LEYENDAS
                parrafo = new Paragraph();
                parrafo.SpacingBefore = 10;
                parrafo.Alignment = Element.ALIGN_JUSTIFIED;
                Chunk cl1 = new Chunk("(*) La veracidad de los datos consignados en el presente " +
                    "documento con respecto a las empresas del Sistema Financiero y los importes " +
                    "adeudados es responsabilidad exclusiva del suscrito.", font_leyenda);
                parrafo.Add(cl1);
                document.Add(parrafo);

                parrafo = new Paragraph();
                parrafo.Alignment = Element.ALIGN_JUSTIFIED;
                
                parrafo.Add(new Chunk("(**) De acuerdo a los términos y condiciones del ", font_leyenda));
                parrafo.Add(new Chunk("Convenio de Compra de Deuda", font_leyenda_cursiva));
                parrafo.Add(new Chunk(", los datos del agendamiento son pasibles de modificación según la "+
                    "disponibilidad de PROSEGUR. El agendamiento debe realizarse dentro de los (5) días "+
                    "hábiles desde la suscripción del ", font_leyenda));
                parrafo.Add(new Chunk("Contrato de Crédito.", font_leyenda_cursiva));
                document.Add(parrafo);

                parrafo = new Paragraph();
                
                parrafo.Alignment = Element.ALIGN_JUSTIFIED;
                parrafo.Add(new Chunk("(***) Los datos de la agencia Banco de Crédito del Perú - BCP para el recojo " +
                    "de cheque(s) de gerencia no negociables(s) son válidos solo para cancelaciones vía dicha modalidad. "
                    , font_leyenda));
                
                
                document.Add(parrafo);

                //TABLA FIRMA
                //TABLA
                float[] columnWidthsF = { 4,  1.5f,  4.5f };
                PdfPTable tableFirma = new PdfPTable(columnWidthsF);
                tableFirma.WidthPercentage = 100f;
                

                PdfPCell cell;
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

                tableFirma.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                tableFirma.AddCell(cell);

                if (facial)
                {

                    Image imageFE = Image.GetInstance(credito.FOTO);
                    imageFE.ScaleToFit(50, 200);

                    float[] column_widths = { 3, 1 };
                    PdfPTable table_imagen = new PdfPTable(column_widths);
                    table_imagen.WidthPercentage = 100f;
                    table_imagen.DefaultCell.UseAscender = true;
                    table_imagen.DefaultCell.UseDescender = true;

                    cell = new PdfPCell(new Phrase("FIRMA ELECTRÓNICA", font_texto_firma_negrita));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, null, solid, null);
                    table_imagen.AddCell(cell);

                    cell = new PdfPCell(imageFE);
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, solid, solid, solid);
                    cell.Rowspan = 5;
                    cell.Padding = 5;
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


                    cell = new PdfPCell(table_imagen);
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_CENTER;
                    
                    tableFirma.AddCell(cell);
                }
                else {
                    cell = new PdfPCell();
                    cell.Border = PdfPCell.NO_BORDER;
                    tableFirma.AddCell(cell);
                }
                


                cell = new PdfPCell(new Phrase("DERRAMA MAGISTERIAL\nDNI: " + credito.GG_DNI, font_detalle));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_TOP;
                cell.CellEvent = new CustomBorder(null, null, solid, null);
                tableFirma.AddCell(cell);

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                tableFirma.AddCell(cell);


                cell = new PdfPCell(new Phrase("FIRMA DEL DOCENTE TITULAR\nDNI: " + credito.ASODNI, font_detalle));
                cell.Border = PdfPCell.NO_BORDER;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.VerticalAlignment = Element.ALIGN_CENTER;
                cell.CellEvent = new CustomBorder(null, null, solid, null);
                tableFirma.AddCell(cell);

                document.Add(tableFirma);

                document.Close();
            }
            catch (Exception e) {
                if (document != null)
                    document.Close();
            }
            return arrayOutputStream_o; 
        }

        private PdfPTable getTableMontoOtorgado(String monto, Font font){

            LineDash solid = new SolidLine();
            solid.setLineaWidth(0.8f);

            float[] columnWidthsF = { 0.5f, 2, 7.5f };
            PdfPTable table = new PdfPTable(columnWidthsF);
            table.HorizontalAlignment = Element.ALIGN_LEFT;
            table.DefaultCell.Border = Rectangle.NO_BORDER;

            PdfPCell cell1 = new PdfPCell(new Phrase("S/", font));
            cell1.Border = PdfPCell.NO_BORDER;
            cell1.HorizontalAlignment = Element.ALIGN_LEFT;
            cell1.VerticalAlignment = Element.ALIGN_TOP;
            table.AddCell(cell1);
            
            PdfPCell cell2 = new PdfPCell(new Phrase(monto, font));
            cell2.Border = PdfPCell.NO_BORDER;
            cell2.PaddingLeft = 5f;
            cell2.PaddingRight = 5f;
            cell2.HorizontalAlignment = Element.ALIGN_CENTER;
            cell2.VerticalAlignment = Element.ALIGN_TOP;
            cell2.CellEvent = new CustomBorder(solid, solid, null, solid);
            table.AddCell(cell2);

            PdfPCell cell3 = new PdfPCell(new Phrase("", font));
            cell3.Border = PdfPCell.NO_BORDER;
            cell3.HorizontalAlignment = Element.ALIGN_LEFT;
            cell3.VerticalAlignment = Element.ALIGN_TOP;
            table.AddCell(cell3);

            return table;
        }

        private PdfPTable getTableDeudas(String razonsocial, String monto, String cuota, Font font)
        {

            LineDash solid = new SolidLine();
            solid.setLineaWidth(0.8f);

            float[] columnWidthsF = { 0.5f, 0.05f, 0.2f, 0.05f, 0.2f };
            PdfPTable table = new PdfPTable(columnWidthsF);
            table.HorizontalAlignment = Element.ALIGN_LEFT;


            PdfPCell cell11 = new PdfPCell(new Phrase("INSTITUCIÓN/RAZÓN SOCIAL", font));
            cell11.Border = PdfPCell.NO_BORDER;
            cell11.PaddingBottom = 5f;
            cell11.HorizontalAlignment = Element.ALIGN_LEFT;
            cell11.VerticalAlignment = Element.ALIGN_TOP;
            table.AddCell(cell11);

            PdfPCell cell12 = new PdfPCell(new Phrase("", font));
            cell12.Border = PdfPCell.NO_BORDER;
            cell12.PaddingBottom = 5f;
            cell12.HorizontalAlignment = Element.ALIGN_LEFT;
            cell12.VerticalAlignment = Element.ALIGN_TOP;
            table.AddCell(cell12);

            PdfPCell cell13 = new PdfPCell(new Phrase("MONTO SOLICITADO", font));
            cell13.Border = PdfPCell.NO_BORDER;
            cell13.PaddingBottom = 5f;
            cell13.HorizontalAlignment = Element.ALIGN_CENTER;
            cell13.VerticalAlignment = Element.ALIGN_TOP;
            table.AddCell(cell13);

            PdfPCell cell14 = new PdfPCell(new Phrase("", font));
            cell14.Border = PdfPCell.NO_BORDER;
            cell14.PaddingBottom = 5f;
            cell14.HorizontalAlignment = Element.ALIGN_LEFT;
            cell14.VerticalAlignment = Element.ALIGN_TOP;
            table.AddCell(cell14);

            PdfPCell cell15 = new PdfPCell(new Phrase("CUOTA", font));
            cell15.Border = PdfPCell.NO_BORDER;
            cell15.PaddingBottom = 5f;
            cell15.HorizontalAlignment = Element.ALIGN_CENTER;
            cell15.VerticalAlignment = Element.ALIGN_TOP;
            table.AddCell(cell15);


            PdfPCell cell21 = new PdfPCell(new Phrase(razonsocial, font));
            cell21.Border = PdfPCell.NO_BORDER;
            cell21.Padding = 2F;
            cell21.HorizontalAlignment = Element.ALIGN_LEFT;
            cell21.VerticalAlignment = Element.ALIGN_TOP;
            cell21.CellEvent = new CustomBorder(solid, null, null, solid);
            table.AddCell(cell21);

            PdfPCell cell22 = new PdfPCell(new Phrase("S/", font));
            cell22.Border = PdfPCell.NO_BORDER;
            cell22.Padding = 2F;
            cell22.HorizontalAlignment = Element.ALIGN_CENTER;
            cell22.VerticalAlignment = Element.ALIGN_TOP;
            cell22.CellEvent = new CustomBorder(solid, null, null, solid);
            table.AddCell(cell22);

            PdfPCell cell23 = new PdfPCell(new Phrase(monto, font));
            cell23.Border = PdfPCell.NO_BORDER;
            cell23.Padding = 2F;
            cell23.HorizontalAlignment = Element.ALIGN_RIGHT;
            cell23.VerticalAlignment = Element.ALIGN_TOP;
            cell23.CellEvent = new CustomBorder(solid, null, null, solid);
            table.AddCell(cell23);

            PdfPCell cell24 = new PdfPCell(new Phrase("S/", font));
            cell24.Border = PdfPCell.NO_BORDER;
            cell24.Padding = 2F;
            cell24.HorizontalAlignment = Element.ALIGN_CENTER;
            cell24.VerticalAlignment = Element.ALIGN_TOP;
            cell24.CellEvent = new CustomBorder(solid, null, null, solid);
            table.AddCell(cell24);

            PdfPCell cell25 = new PdfPCell(new Phrase(cuota, font));
            cell25.Border = PdfPCell.NO_BORDER;
            cell25.Padding = 2F;
            cell25.HorizontalAlignment = Element.ALIGN_RIGHT;
            cell25.VerticalAlignment = Element.ALIGN_TOP;
            cell25.CellEvent = new CustomBorder(solid, solid, null, solid);
            table.AddCell(cell25);

            return table;
        }


        private PdfPTable getTableDatosAgendamiento(String agencia, String direccion, 
            String fecha, String hora, Font font)
        {

            LineDash solid = new SolidLine();
            solid.setLineaWidth(0.8f);

            float[] columnWidthsF = { 0.2f, 0.5f, 0.2f, 0.1f};
            PdfPTable table = new PdfPTable(columnWidthsF);
            table.HorizontalAlignment = Element.ALIGN_LEFT;


            PdfPCell cell11 = new PdfPCell(new Phrase("AGENCIA BANCARIA", font));
            cell11.Border = PdfPCell.NO_BORDER;
            cell11.PaddingBottom = 5f;
            cell11.HorizontalAlignment = Element.ALIGN_CENTER;
            cell11.VerticalAlignment = Element.ALIGN_TOP;
            table.AddCell(cell11);

            PdfPCell cell12 = new PdfPCell(new Phrase("DIRECCIÓN DE LA AGENCIA BANCARIA", font));
            cell12.Border = PdfPCell.NO_BORDER;
            cell12.PaddingBottom = 5f;
            cell12.HorizontalAlignment = Element.ALIGN_LEFT;
            cell12.VerticalAlignment = Element.ALIGN_TOP;
            table.AddCell(cell12);

            PdfPCell cell13 = new PdfPCell(new Phrase("FECHA AGENDADA", font));
            cell13.Border = PdfPCell.NO_BORDER;
            cell13.PaddingBottom = 5f;
            cell13.HorizontalAlignment = Element.ALIGN_CENTER;
            cell13.VerticalAlignment = Element.ALIGN_TOP;
            table.AddCell(cell13);

            PdfPCell cell14 = new PdfPCell(new Phrase("HORA", font));
            cell14.Border = PdfPCell.NO_BORDER;
            cell14.PaddingBottom = 5f;
            cell14.HorizontalAlignment = Element.ALIGN_LEFT;
            cell14.VerticalAlignment = Element.ALIGN_TOP;
            table.AddCell(cell14);


            PdfPCell cell21 = new PdfPCell(new Phrase(agencia, font));
            cell21.Border = PdfPCell.NO_BORDER;
            cell21.Padding = 2F;
            cell21.HorizontalAlignment = Element.ALIGN_LEFT;
            cell21.VerticalAlignment = Element.ALIGN_TOP;
            cell21.CellEvent = new CustomBorder(solid, null, null, solid);
            table.AddCell(cell21);

            PdfPCell cell22 = new PdfPCell(new Phrase(direccion, font));
            cell22.Border = PdfPCell.NO_BORDER;
            cell22.Padding = 2F;
            cell22.HorizontalAlignment = Element.ALIGN_LEFT;
            cell22.VerticalAlignment = Element.ALIGN_TOP;
            cell22.CellEvent = new CustomBorder(solid, null, null, solid);
            table.AddCell(cell22);

            PdfPCell cell23 = new PdfPCell(new Phrase(fecha, font));
            cell23.Border = PdfPCell.NO_BORDER;
            cell23.Padding = 2F;
            cell23.HorizontalAlignment = Element.ALIGN_CENTER;
            cell23.VerticalAlignment = Element.ALIGN_TOP;
            cell23.CellEvent = new CustomBorder(solid, null, null, solid);
            table.AddCell(cell23);

            PdfPCell cell24 = new PdfPCell(new Phrase(hora, font));
            cell24.Border = PdfPCell.NO_BORDER;
            cell24.Padding = 2F;
            cell24.HorizontalAlignment = Element.ALIGN_CENTER;
            cell24.VerticalAlignment = Element.ALIGN_TOP;
            cell24.CellEvent = new CustomBorder(solid, solid, null, solid);
            table.AddCell(cell24);


            return table;
        }

        private PdfPTable getTableDatosRecojoCheques(String agencia, String codigo, Font font)
        {

            LineDash solid = new SolidLine();
            solid.setLineaWidth(0.8f);

            float[] columnWidthsF = { 0.8f, 0.2f };
            PdfPTable table = new PdfPTable(columnWidthsF);
            table.HorizontalAlignment = Element.ALIGN_LEFT;


            PdfPCell cell11 = new PdfPCell(new Phrase("AGENCIA", font));
            cell11.Border = PdfPCell.NO_BORDER;
            cell11.PaddingBottom = 5f;
            cell11.HorizontalAlignment = Element.ALIGN_LEFT;
            cell11.VerticalAlignment = Element.ALIGN_TOP;
            table.AddCell(cell11);

            PdfPCell cell12 = new PdfPCell(new Phrase("COD.", font));
            cell12.Border = PdfPCell.NO_BORDER;
            cell12.PaddingBottom = 5f;
            cell12.HorizontalAlignment = Element.ALIGN_LEFT;
            cell12.VerticalAlignment = Element.ALIGN_TOP;
            table.AddCell(cell12);

            PdfPCell cell21 = new PdfPCell(new Phrase(agencia, font));
            cell21.Border = PdfPCell.NO_BORDER;
            cell21.Padding = 2F;
            cell21.HorizontalAlignment = Element.ALIGN_LEFT;
            cell21.VerticalAlignment = Element.ALIGN_TOP;
            cell21.CellEvent = new CustomBorder(solid, null, null, solid);
            table.AddCell(cell21);

            PdfPCell cell22 = new PdfPCell(new Phrase(codigo, font));
            cell22.Border = PdfPCell.NO_BORDER;
            cell22.Padding = 2F;
            cell22.HorizontalAlignment = Element.ALIGN_LEFT;
            cell22.VerticalAlignment = Element.ALIGN_TOP;
            cell22.CellEvent = new CustomBorder(solid, null, null, solid);
            table.AddCell(cell22);

            return table;
        }
    }
}