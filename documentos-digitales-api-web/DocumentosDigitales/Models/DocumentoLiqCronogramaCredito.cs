using iTextSharp.text;
using iTextSharp.text.pdf;
using Org.BouncyCastle.Asn1.Ocsp;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web;
using System.Web.Helpers;
using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;

namespace DocumentosDigitales.Models
{
    public class DocumentoLiqCronogramaCredito
    {
        public MemoryStream DocLiqCronogramaPagos(LidCronoCredCab cabecera, List<CronogramaDetalle> detalles, CronogramaTotales totales) {
            MemoryStream arrayOutputStream_o = new MemoryStream();
            Document document = new Document(PageSize.A4);
            try
            {
                document.SetMargins(20, 20, 90, 10);
                PdfWriter writer = PdfWriter.GetInstance(document, arrayOutputStream_o);
                PreCabecera objCab = new PreCabecera();
                objCab.FECHA = cabecera.FECHA;
                objCab.HORA= cabecera.HORA;
                writer.PageEvent = new HeaderNAPageEventV4(objCab);
                document.Open();

                //BaseColor color_principal=new BaseColor(0, 114, 188);
                Font letra_comunicado = FontFactory.GetFont("Arial", 11F, Font.BOLD);

                float[] columnWidths = { 0.7f,0.1f, 0.8f, 0.6f, 0.1f, 0.5f, 1, 0.1f, 1 };
                PdfPTable datos = new PdfPTable(columnWidths);
                datos.WidthPercentage = 100f;
                datos.DefaultCell.UseAscender = true;
                datos.DefaultCell.UseDescender = true;
                LineDash solid = new SolidLine();


                solid.setLineaWidth(0.5f);

                Font letra_bold = FontFactory.GetFont("Arial", 9F, Font.BOLD);
                //Font letra_pequena = FontFactory.GetFont("Helvetica", 6F, Font.NORMAL);
                Font letra_normal = FontFactory.GetFont("Arial", 7F, Font.NORMAL);
                Font letra_notas = FontFactory.GetFont("Arial", 7F, Font.NORMAL);
                Font letra_notas_Verdana = FontFactory.GetFont("Verdana", 7F, Font.NORMAL);
                Font font_texto_firma = FontFactory.GetFont("Arial", 10F, Font.NORMAL);
                Font font_texto_firma_negrita = FontFactory.GetFont("Arial", 10F, Font.BOLD);
                string pagoDes="";
                if (cabecera.FORPAGOID.Equals("18")) pagoDes = "POR EL \"BANCO DE LA NACION\""; else pagoDes = "POR \"PLANILLA DE HABERES\"";

                PdfPCell cell_x = new PdfPCell(new Phrase("CRONOGRAMA DE PAGOS N°:" + cabecera.CREDID +" AL "+ cabecera.FECHA, letra_comunicado));
                cell_x.Border = PdfPCell.NO_BORDER;
                cell_x.Colspan = 9;
                cell_x.VerticalAlignment = Element.ALIGN_TOP;
                cell_x.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_x.CellEvent = new CustomBorder(null, null, null, null);
                datos.AddCell(cell_x);


                cell_x = new PdfPCell(new Phrase("(EN SOLES)", letra_bold));
                cell_x.Border = PdfPCell.NO_BORDER;
                cell_x.Colspan = 4;
                cell_x.VerticalAlignment = Element.ALIGN_TOP;
                cell_x.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_x.CellEvent = new CustomBorder(null, null, null, null);
                datos.AddCell(cell_x);

                cell_x = new PdfPCell(new Phrase(cabecera.ESTA_CRED , letra_bold));
                cell_x.Border = PdfPCell.NO_BORDER;
                cell_x.Colspan = 5;
                cell_x.VerticalAlignment = Element.ALIGN_TOP;
                cell_x.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_x.CellEvent = new CustomBorder(null, null, null, null);
                datos.AddCell(cell_x);

                
                cell_x = new PdfPCell(new Phrase(" ", letra_bold));
                cell_x.Border = PdfPCell.NO_BORDER;
                cell_x.Colspan = 1;
                cell_x.VerticalAlignment = Element.ALIGN_TOP;
                cell_x.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_x.CellEvent = new CustomBorder(null, null, null, null);
                datos.AddCell(cell_x);

                cell_x = new PdfPCell(new Phrase(pagoDes, letra_notas_Verdana));
                cell_x.Border = PdfPCell.NO_BORDER;
                cell_x.Colspan = 8;
                cell_x.VerticalAlignment = Element.ALIGN_TOP;
                cell_x.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_x.CellEvent = new CustomBorder(null, null, null, null);
                datos.AddCell(cell_x);


                PdfPCell cell = new PdfPCell(new Phrase("Código Modular" , letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(":" , letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(cabecera.ASOCODMOD, letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("O. Otorg. " , letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(cabecera.OFDESID + "-"+ cabecera.OFDESNOM ,letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.Colspan = 4;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Fecha", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(cabecera.CREFOTORG, letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Use", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(cabecera.USEID +"-"+ cabecera.UGEL, letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.Colspan = 4;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);


                cell = new PdfPCell(new Phrase("Tipo De Crédito", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(cabecera.TIPCREID+"-"+cabecera.TIPCREDES+" "+cabecera.TIPO, letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.Colspan = 9;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Señor(a)", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(cabecera.ASOAPENOMDNI, letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.Colspan = 9;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("N° Crédito", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(cabecera.CREDID, letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.Colspan = 4;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Monto (S/)", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                string monto = string.Format("{0:#,##0.00}", cabecera.CREMTOOTOR);

                cell = new PdfPCell(new Phrase(monto, letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Interés", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(cabecera.CREINTERES+"%", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Fdo. Desg", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(cabecera.TASFONDES+"%", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Nro Cuotas", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(cabecera.CRENUMCUO + "  (" + string.Format("{0:#,##0}", totales.CUO_PEN) + " - Cuotas Por Pagar)", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);



                cell = new PdfPCell(new Phrase("Gastos/Flat", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(cabecera.CREDFLAT+"%", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.Colspan = 4;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Situación Otorgamiento", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(cabecera.ASOTIPID_OTOR + "-"+cabecera.ASOTIPDES_OTOR, letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);


                cell = new PdfPCell(new Phrase("Cuenta Ahorros", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(cabecera.ASONCTA +" - [" + cabecera.SITCTA+"]", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.Colspan = 4;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Situación Actual", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(cabecera.ASOTIPID + "-" + cabecera.ASOTIPDES, letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase("Desembolsado", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.HorizontalAlignment = Element.ALIGN_LEFT;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(":", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);

                cell = new PdfPCell(new Phrase(cabecera.TIPDESEID + " - "+cabecera.TIPDESEDES, letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.Colspan = 7;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(null, null, null, null);
                cell.PaddingBottom = 5;
                datos.AddCell(cell);   
                
                document.Add(datos);

                //cronograma

                float[] widths_cr = { 0.4f, 0.8f, 0.8f, 0.7f, 0.7f, 0.7f, 0.6f, 0.6f, 0.6f, 0.6f, 0.6f, 1.8f};
                PdfPTable cronograma = null;
        
                    decimal? CUOTAPAGAR = 0;
                    decimal? AMORT = 0;
                    decimal? INTERES1 = 0;
                    decimal? INTERESCO = 0;
                    decimal? INTERESPR = 0;
                    decimal? FONDODESG = 0;
                    decimal? GASTOFLAT = 0;
                    decimal? CUOTAPAGADA = 0;
                    decimal? EXCESOS = 0;

                cronograma = new PdfPTable(widths_cr);
                cronograma.WidthPercentage = 100f;
                cronograma.DefaultCell.UseAscender = true;
                cronograma.DefaultCell.UseDescender = true;
                cronograma.SpacingAfter = 10;


                for (int i = 0; i < detalles.Count; i++)
                {            


                        if (i==0)
                    {
                        PdfPCell cell_1 = new PdfPCell(new Phrase("N°", letra_normal));
                        cell_1.Border = PdfPCell.NO_BORDER;
                        cell_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_1.CellEvent = new CustomBorder(null, null, solid, null);
                        cronograma.AddCell(cell_1);

                        cell_1 = new PdfPCell(new Phrase("Fecha", letra_normal));
                        cell_1.Border = PdfPCell.NO_BORDER;
                        cell_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_1.CellEvent = new CustomBorder(null, null, solid, null);
                        cronograma.AddCell(cell_1);

                        cell_1 = new PdfPCell(new Phrase("Cuota a", letra_normal));
                        cell_1.Border = PdfPCell.NO_BORDER;
                        cell_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_1.CellEvent = new CustomBorder(null, null, solid, null);
                        cronograma.AddCell(cell_1);

                        cell_1 = new PdfPCell(new Phrase("Amort.", letra_normal));
                        cell_1.Border = PdfPCell.NO_BORDER;
                        cell_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_1.CellEvent = new CustomBorder(null, null, solid, null);
                        cronograma.AddCell(cell_1);


                        cell_1 = new PdfPCell(new Phrase("Interés", letra_normal));
                        cell_1.Border = PdfPCell.NO_BORDER;
                        cell_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_1.CellEvent = new CustomBorder(null, null, solid, null);
                        cronograma.AddCell(cell_1);

                        cell_1 = new PdfPCell(new Phrase("Interés (S/)", letra_normal));
                        cell_1.Border = PdfPCell.NO_BORDER;
                        cell_1.Colspan = 2;
                        cell_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_1.CellEvent = new CustomBorder(null, null, solid, null);
                        cronograma.AddCell(cell_1);

                        cell_1 = new PdfPCell(new Phrase("Fondo", letra_normal));
                        cell_1.Border = PdfPCell.NO_BORDER;
                        cell_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_1.CellEvent = new CustomBorder(null, null, solid, null);
                        cronograma.AddCell(cell_1);

                        cell_1 = new PdfPCell(new Phrase("Gastos +", letra_normal));
                        cell_1.Border = PdfPCell.NO_BORDER;
                        cell_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_1.CellEvent = new CustomBorder(null, null, solid, null);
                        cronograma.AddCell(cell_1);

                        cell_1 = new PdfPCell(new Phrase("Cuota", letra_normal));
                        cell_1.Border = PdfPCell.NO_BORDER;
                        cell_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_1.CellEvent = new CustomBorder(null, null, solid, null);
                        cronograma.AddCell(cell_1);

                        cell_1 = new PdfPCell(new Phrase("Excesos", letra_normal));
                        cell_1.Border = PdfPCell.NO_BORDER;

                        cell_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_1.CellEvent = new CustomBorder(null, null, solid, null);
                        cronograma.AddCell(cell_1);

                        cell_1 = new PdfPCell(new Phrase("", letra_normal));
                        cell_1.Border = PdfPCell.NO_BORDER;
                        cell_1.Colspan = 2;
                        cell_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_1.CellEvent = new CustomBorder(null, null, solid, null);
                        cronograma.AddCell(cell_1);
                        ////-----------------------------------------------------------------------------------
                        cell_1 = new PdfPCell(new Phrase("Cuo", letra_normal));
                        cell_1.Border = PdfPCell.NO_BORDER;
                        cell_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_1.CellEvent = new CustomBorder(null, null, null, null);
                        cronograma.AddCell(cell_1);

                        cell_1 = new PdfPCell(new Phrase("Vencimiento", letra_normal));
                        cell_1.Border = PdfPCell.NO_BORDER;
                        cell_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_1.CellEvent = new CustomBorder(null, null, null, null);
                        cronograma.AddCell(cell_1);


                        cell_1 = new PdfPCell(new Phrase("Pagar", letra_normal));
                        cell_1.Border = PdfPCell.NO_BORDER;
                        cell_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_1.CellEvent = new CustomBorder(null, null, null, null);
                        cronograma.AddCell(cell_1);

                        cell_1 = new PdfPCell(new Phrase("(S/)", letra_normal));
                        cell_1.Border = PdfPCell.NO_BORDER;
                        cell_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_1.CellEvent = new CustomBorder(null, null, null, null);
                        cronograma.AddCell(cell_1);

                        cell_1 = new PdfPCell(new Phrase("(a)+(b)", letra_normal));
                        cell_1.Border = PdfPCell.NO_BORDER;
                        cell_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_1.CellEvent = new CustomBorder(null, null, null, null);
                        cronograma.AddCell(cell_1);


                        cell_1 = new PdfPCell(new Phrase("Comp.", letra_normal));
                        cell_1.Border = PdfPCell.NO_BORDER;
                        cell_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_1.CellEvent = new CustomBorder(null, null, null, null);
                        cronograma.AddCell(cell_1);

                        cell_1 = new PdfPCell(new Phrase("Proc.", letra_normal));
                        cell_1.Border = PdfPCell.NO_BORDER;
                        cell_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_1.CellEvent = new CustomBorder(null, null, null, null);
                        cronograma.AddCell(cell_1);

                        cell_1 = new PdfPCell(new Phrase("Desg", letra_normal));
                        cell_1.Border = PdfPCell.NO_BORDER;
                        cell_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_1.CellEvent = new CustomBorder(null, null, null, null);
                        cronograma.AddCell(cell_1);

                        cell_1 = new PdfPCell(new Phrase("Flat", letra_normal));
                        cell_1.Border = PdfPCell.NO_BORDER;
                        cell_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_1.CellEvent = new CustomBorder(null, null, null, null);
                        cronograma.AddCell(cell_1);

                        cell_1 = new PdfPCell(new Phrase("Pagada", letra_normal));
                        cell_1.Border = PdfPCell.NO_BORDER;
                        cell_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_1.CellEvent = new CustomBorder(null, null, null, null);
                        cronograma.AddCell(cell_1);

                        cell_1 = new PdfPCell(new Phrase("(S/)", letra_normal));
                        cell_1.Border = PdfPCell.NO_BORDER;
                        cell_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_1.CellEvent = new CustomBorder(null, null, null, null);
                        cronograma.AddCell(cell_1);

                        cell_1 = new PdfPCell(new Phrase("Estados", letra_normal));
                        cell_1.Border = PdfPCell.NO_BORDER;
                        cell_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_1.CellEvent = new CustomBorder(null, null, null, null);
                        cronograma.AddCell(cell_1);
                        /////----
                        cell_1 = new PdfPCell(new Phrase("", letra_normal));
                        cell_1.Border = PdfPCell.NO_BORDER;
                        cell_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_1.PaddingBottom = 3;
                        cell_1.CellEvent = new CustomBorder(null, null, null, solid);
                        cronograma.AddCell(cell_1);

                        cell_1 = new PdfPCell(new Phrase("", letra_normal));
                        cell_1.Border = PdfPCell.NO_BORDER;
                        cell_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_1.PaddingBottom = 3;
                        cell_1.CellEvent = new CustomBorder(null, null, null, solid);
                        cronograma.AddCell(cell_1);


                        cell_1 = new PdfPCell(new Phrase("(S/)", letra_normal));
                        cell_1.Border = PdfPCell.NO_BORDER;
                        cell_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_1.PaddingBottom = 3;
                        cell_1.CellEvent = new CustomBorder(null, null, null, solid);
                        cronograma.AddCell(cell_1);

                        cell_1 = new PdfPCell(new Phrase("", letra_normal));
                        cell_1.Border = PdfPCell.NO_BORDER;
                        cell_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_1.PaddingBottom = 3;
                        cell_1.CellEvent = new CustomBorder(null, null, null, solid);
                        cronograma.AddCell(cell_1);

                        cell_1 = new PdfPCell(new Phrase("(S/)", letra_normal));
                        cell_1.Border = PdfPCell.NO_BORDER;
                        cell_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_1.PaddingBottom = 3;
                        cell_1.CellEvent = new CustomBorder(null, null, null, solid);
                        cronograma.AddCell(cell_1);


                        cell_1 = new PdfPCell(new Phrase("(a)", letra_normal));
                        cell_1.Border = PdfPCell.NO_BORDER;
                        cell_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_1.PaddingBottom = 3;
                        cell_1.CellEvent = new CustomBorder(null, null, null, solid);
                        cronograma.AddCell(cell_1);

                        cell_1 = new PdfPCell(new Phrase("(b)", letra_normal));
                        cell_1.Border = PdfPCell.NO_BORDER;
                        cell_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_1.PaddingBottom = 3;
                        cell_1.CellEvent = new CustomBorder(null, null, null, solid);
                        cronograma.AddCell(cell_1);

                        cell_1 = new PdfPCell(new Phrase("(S/)", letra_normal));
                        cell_1.Border = PdfPCell.NO_BORDER;
                        cell_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_1.PaddingBottom = 3;
                        cell_1.CellEvent = new CustomBorder(null, null, null, solid);
                        cronograma.AddCell(cell_1);

                        cell_1 = new PdfPCell(new Phrase("(S/)", letra_normal));
                        cell_1.Border = PdfPCell.NO_BORDER;
                        cell_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_1.PaddingBottom = 3;
                        cell_1.CellEvent = new CustomBorder(null, null, null, solid);
                        cronograma.AddCell(cell_1);

                        cell_1 = new PdfPCell(new Phrase("(S/)", letra_normal));
                        cell_1.Border = PdfPCell.NO_BORDER;
                        cell_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_1.PaddingBottom = 3;
                        cell_1.CellEvent = new CustomBorder(null, null, null, solid);
                        cronograma.AddCell(cell_1);

                        cell_1 = new PdfPCell(new Phrase("", letra_normal));
                        cell_1.Border = PdfPCell.NO_BORDER;
                        cell_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_1.PaddingBottom = 3;
                        cell_1.CellEvent = new CustomBorder(null, null, null, solid);
                        cronograma.AddCell(cell_1);

                        cell_1 = new PdfPCell(new Phrase("", letra_normal));
                        cell_1.Border = PdfPCell.NO_BORDER;
                        cell_1.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_1.PaddingBottom = 3;
                        cell_1.CellEvent = new CustomBorder(null, null, null, solid);
                        cronograma.AddCell(cell_1);

                    } 
                        

           

                    CronogramaDetalle obj = detalles[i];

                    string numcuo = "" + Convert.ToInt32(obj.CRECUOTA);
                    string fecven = obj.CREFVEN;
                    string cuopag = string.Format("{0:#,##0.00}", obj.CREMTO);
                    string amort = string.Format("{0:#,##0.00}", obj.AMORT);
                    string interes = string.Format("{0:#,##0.00}", obj.INTER);
                    string interesComp = string.Format("{0:#,##0.00}", obj.INT_COMP);
                    string interesProc = string.Format("{0:#,##0.00}", obj.INT_PROC);
                    string fondesgr = string.Format("{0:#,##0.00}", obj.DESGR);
                    string gastoflat = string.Format("{0:#,##0.00}", obj.GASTO);
                    string cuotapagada = string.Format("{0:#,##0.00}", obj.CREMTOCOB);
                    string excesos = string.Format("{0:#,##0.00}", obj.CREMTOEXC);
                    string estado = obj.CREESTADO;

                    CUOTAPAGAR = CUOTAPAGAR + obj.CREMTO;
                    AMORT = AMORT + obj.AMORT;
                    INTERES1 = INTERES1+ obj.INTER;
                    INTERESCO = INTERESCO+ obj.INT_COMP;
                    INTERESPR = INTERESPR+ obj.INT_PROC;
                    FONDODESG = FONDODESG+ obj.DESGR;
                    GASTOFLAT = GASTOFLAT+ obj.GASTO;
                    CUOTAPAGADA = CUOTAPAGADA+ obj.CREMTOCOB;
                    EXCESOS = EXCESOS+ obj.CREMTOEXC;

                    cell = new PdfPCell(new Phrase(numcuo, letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.PaddingRight = 1;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    cronograma.AddCell(cell);

                    cell = new PdfPCell(new Phrase(fecven, letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    cronograma.AddCell(cell);

                    cell = new PdfPCell(new Phrase(cuopag, letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.PaddingRight = 3;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    cronograma.AddCell(cell);

                    cell = new PdfPCell(new Phrase(amort, letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.PaddingRight = 3;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    cronograma.AddCell(cell);

                    cell = new PdfPCell(new Phrase(interes, letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.PaddingRight = 3;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    cronograma.AddCell(cell);

                    cell = new PdfPCell(new Phrase(interesComp, letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.PaddingRight = 3;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    cronograma.AddCell(cell);

                    cell = new PdfPCell(new Phrase(interesProc, letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.PaddingRight = 3;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    cronograma.AddCell(cell);

                    cell = new PdfPCell(new Phrase(fondesgr, letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.PaddingRight = 3;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    cronograma.AddCell(cell);

                    cell = new PdfPCell(new Phrase(gastoflat, letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.PaddingRight = 3;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    cronograma.AddCell(cell);

                    cell = new PdfPCell(new Phrase(cuotapagada, letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.PaddingRight = 3;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    cronograma.AddCell(cell);

                    cell = new PdfPCell(new Phrase(excesos, letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.PaddingRight = 3;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    cronograma.AddCell(cell);

                    cell = new PdfPCell(new Phrase(estado, letra_notas));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;                    
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    cronograma.AddCell(cell);                  

                    
                }

                PdfPCell cell_t = new PdfPCell(new Phrase("TOTALES: ", letra_normal));
                cell_t.Border = PdfPCell.NO_BORDER;
                cell_t.VerticalAlignment = Element.ALIGN_TOP;
                cell_t.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_t.PaddingRight = 1;
                cell_t.Padding = 3;
                cell_t.Colspan = 2;
                cell_t.CellEvent = new CustomBorder(null, null, solid, null);
                cell_t.FixedHeight = 15;
                cronograma.AddCell(cell_t);

                cell_t = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", CUOTAPAGAR), letra_normal));
                cell_t.Border = PdfPCell.NO_BORDER;
                cell_t.VerticalAlignment = Element.ALIGN_TOP;
                cell_t.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_t.PaddingRight = 3;
                cell_t.Padding = 3;
                cell_t.CellEvent = new CustomBorder(null, null, solid, null);
                cell_t.FixedHeight = 15;
                cronograma.AddCell(cell_t);

                cell_t = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", AMORT), letra_normal));
                cell_t.Border = PdfPCell.NO_BORDER;
                cell_t.VerticalAlignment = Element.ALIGN_TOP;
                cell_t.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_t.PaddingRight = 3;
                cell_t.Padding = 3;
                cell_t.CellEvent = new CustomBorder(null, null, solid, null);
                cell_t.FixedHeight = 15;
                cronograma.AddCell(cell_t);

                cell_t = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", INTERES1), letra_normal));
                cell_t.Border = PdfPCell.NO_BORDER;
                cell_t.VerticalAlignment = Element.ALIGN_TOP;
                cell_t.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_t.PaddingRight = 3;
                cell_t.Padding = 3;
                cell_t.CellEvent = new CustomBorder(null, null, solid, null);
                cell_t.FixedHeight = 15;
                cronograma.AddCell(cell_t);

                cell_t = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", INTERESCO), letra_normal));
                cell_t.Border = PdfPCell.NO_BORDER;
                cell_t.VerticalAlignment = Element.ALIGN_TOP;
                cell_t.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_t.PaddingRight = 3;
                cell_t.Padding = 3;
                cell_t.CellEvent = new CustomBorder(null, null, solid, null);
                cell_t.FixedHeight = 15;
                cronograma.AddCell(cell_t);

                cell_t = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", INTERESPR), letra_normal));
                cell_t.Border = PdfPCell.NO_BORDER;
                cell_t.VerticalAlignment = Element.ALIGN_TOP;
                cell_t.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_t.PaddingRight = 3;
                cell_t.Padding = 3;
                cell_t.CellEvent = new CustomBorder(null, null, solid, null);
                cell_t.FixedHeight = 15;
                cronograma.AddCell(cell_t);

                cell_t = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", FONDODESG), letra_normal));
                cell_t.Border = PdfPCell.NO_BORDER;
                cell_t.VerticalAlignment = Element.ALIGN_TOP;
                cell_t.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_t.PaddingRight = 3;
                cell_t.Padding = 3;
                cell_t.CellEvent = new CustomBorder(null, null, solid, null);
                cell_t.FixedHeight = 15;
                cronograma.AddCell(cell_t);

                cell_t = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", GASTOFLAT), letra_normal));
                cell_t.Border = PdfPCell.NO_BORDER;
                cell_t.VerticalAlignment = Element.ALIGN_TOP;
                cell_t.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_t.PaddingRight = 3;
                cell_t.Padding = 3;
                cell_t.CellEvent = new CustomBorder(null, null, solid, null);
                cell_t.FixedHeight = 15;
                cronograma.AddCell(cell_t);

                cell_t = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", CUOTAPAGADA), letra_normal));
                cell_t.Border = PdfPCell.NO_BORDER;
                cell_t.VerticalAlignment = Element.ALIGN_TOP;
                cell_t.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_t.PaddingRight = 3;
                cell_t.Padding = 3;
                cell_t.CellEvent = new CustomBorder(null, null, solid, null);
                cell_t.FixedHeight = 15;
                cronograma.AddCell(cell_t);

                cell_t = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", EXCESOS), letra_normal));
                cell_t.Border = PdfPCell.NO_BORDER;
                cell_t.VerticalAlignment = Element.ALIGN_TOP;
                cell_t.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_t.PaddingRight = 2;
                cell_t.Padding = 3;
                cell_t.CellEvent = new CustomBorder(null, null, solid, null);
                cell_t.FixedHeight = 15;
                cronograma.AddCell(cell_t);


                cell_t = new PdfPCell(new Phrase("", letra_normal));
                cell_t.Border = PdfPCell.NO_BORDER;
                cell_t.VerticalAlignment = Element.ALIGN_TOP;
                cell_t.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_t.PaddingRight = 1;
                cell_t.Padding = 3;
                cell_t.CellEvent = new CustomBorder(null, null, solid, null);
                cell_t.FixedHeight = 15;
                cronograma.AddCell(cell_t);

                cell_t = new PdfPCell();
                cell_t.Border = PdfPCell.NO_BORDER;
                cell_t.VerticalAlignment = Element.ALIGN_TOP;
                cell_t.HorizontalAlignment = Element.ALIGN_CENTER;
                cronograma.AddCell(cell_t);

                document.Add(cronograma);

                // Saldos

                float[] widths_Sal = { 1.5f, 2f, 0.3f, 0.1f, 1, 1,1.5f };
                PdfPTable Saldos = null;

                string CUO_VEN = string.Format("{0:#,##0}", totales.CUO_VEN);
                string TOT_VEN = string.Format("{0:#,##0.00}", totales.TOT_VEN);
                string CUO_DIF = string.Format("{0:#,##0}", totales.CUO_DIF);
                string TOT_DIF = string.Format("{0:#,##0.00}", totales.TOT_DIF);
                string CUO_PEN = string.Format("{0:#,##0}", totales.CUO_PEN);
                string TOT_PEN = string.Format("{0:#,##0.00}", totales.TOT_PEN);
                string DEU_TOT = string.Format("{0:#,##0.00}", totales.DEU_TOT);
                string CUO_PRO_COB = string.Format("{0:#,##0}", totales.CUO_PRO_COB);
                string TOT_PRO_COB = string.Format("{0:#,##0.00}", totales.TOT_PRO_COB);

                string MONTOAPAGAR  = string.Format("{0:#,##0.00}", totales.MONTOAPAGAR);
                string TOT_CUOTAS   = string.Format("{0:#,##0}", totales.CUO_VEN + totales.CUO_DIF + totales.CUO_PEN+ totales.CUO_PRO_COB);


                Saldos = new PdfPTable(widths_Sal);
                Saldos.WidthPercentage = 100f;
                Saldos.DefaultCell.UseAscender = true;
                Saldos.DefaultCell.UseDescender = true;
                Saldos.SpacingAfter = 20;

                PdfPCell cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.CellEvent = new CustomBorder(null, null, solid, solid);
                Saldos.AddCell(cell_s);

                 cell_s = new PdfPCell(new Phrase("SALDO DE DEUDA TOTAL", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.CellEvent = new CustomBorder(null, null, solid, solid);
                Saldos.AddCell(cell_s);

                 cell_s = new PdfPCell(new Phrase("S/", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_s.CellEvent = new CustomBorder(null, null, solid, solid);
                Saldos.AddCell(cell_s);

                 cell_s = new PdfPCell(new Phrase(":", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_s.CellEvent = new CustomBorder(null, null, solid, solid);
                Saldos.AddCell(cell_s);

  
                cell_s = new PdfPCell(new Phrase(DEU_TOT, letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_s.CellEvent = new CustomBorder(null, null, solid, solid);
                Saldos.AddCell(cell_s);

                 cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_s.CellEvent = new CustomBorder(null, null, solid, solid);
                Saldos.AddCell(cell_s);

                 cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_s.CellEvent = new CustomBorder(null, null, solid, solid);
                Saldos.AddCell(cell_s);
                //---
                cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_s.CellEvent = new CustomBorder(null, null, solid, null);
                Saldos.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("SALDO DE CUOTA VENCIDAS", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.CellEvent = new CustomBorder(null, null, solid, null);
                Saldos.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("S/", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_s.CellEvent = new CustomBorder(null, null, solid, null);
                Saldos.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase(":", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_s.CellEvent = new CustomBorder(null, null, solid, null);
                Saldos.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase(TOT_VEN, letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_s.CellEvent = new CustomBorder(null, null, solid, null);
                Saldos.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("("+CUO_VEN+")", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_s.CellEvent = new CustomBorder(null, null, solid, null);
                Saldos.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_s.CellEvent = new CustomBorder(null, null, solid, null);
                Saldos.AddCell(cell_s);


                //----
                cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                Saldos.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("SALDO DE CUOTAS DIFERIDAS", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                Saldos.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("S/", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                Saldos.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase(":", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                Saldos.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase(TOT_DIF, letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                Saldos.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("("+CUO_DIF+")", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                Saldos.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                Saldos.AddCell(cell_s);


                //------
                cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                Saldos.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("SALDO DE CUOTAS PENDIENTES", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                Saldos.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("S/", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                Saldos.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase(":", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                Saldos.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase(TOT_PEN, letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                Saldos.AddCell(cell_s);


                cell_s = new PdfPCell(new Phrase("("+CUO_PEN+")", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                Saldos.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                Saldos.AddCell(cell_s);

                
                cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                Saldos.AddCell(cell_s);
                             

                cell_s = new PdfPCell(new Phrase("SALDO DE CUO. EN PRO DE COBRANZA", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                Saldos.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("S/", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                Saldos.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase(":", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                Saldos.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase(TOT_PRO_COB, letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                Saldos.AddCell(cell_s);


                cell_s = new PdfPCell(new Phrase("(" +(CUO_PRO_COB) + ")", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                Saldos.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                Saldos.AddCell(cell_s);


                cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                Saldos.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("MONTO A PAGAR", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                Saldos.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("S/", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                Saldos.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase(":", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                Saldos.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase(MONTOAPAGAR, letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_s.CellEvent = new CustomBorder(null, null, solid, null);
                Saldos.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("(" + TOT_CUOTAS + ")", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_s.CellEvent = new CustomBorder(null, null, solid, null);
                Saldos.AddCell(cell_s);

                cell_s = new PdfPCell(new Phrase("", letra_normal));
                cell_s.Border = PdfPCell.NO_BORDER;
                cell_s.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_s.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_s.CellEvent = new CustomBorder(null, null, null, null);
                Saldos.AddCell(cell_s);

                document.Add(Saldos);
                //---------------


                float[] widths_Not = { 1, 0.1f, 0.1f, 4, 0.5f};
                PdfPTable Notas = null;

                Notas = new PdfPTable(widths_Not);
                Notas.WidthPercentage = 100f;
                Notas.DefaultCell.UseAscender = true;
                Notas.DefaultCell.UseDescender = true;
                Notas.SpacingAfter = 5;

                PdfPCell cell_N = new PdfPCell(new Phrase("NOTA", letra_notas));
                cell_N.Border = PdfPCell.NO_BORDER;
                cell_N.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_N.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_N.CellEvent = new CustomBorder(null, null, null, null);
                Notas.AddCell(cell_N);

                cell_N = new PdfPCell(new Phrase(":", letra_notas));
                cell_N.Border = PdfPCell.NO_BORDER;
                cell_N.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_N.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_N.CellEvent = new CustomBorder(null, null, null, null);
                Notas.AddCell(cell_N);

                cell_N = new PdfPCell(new Phrase("-", letra_notas));
                cell_N.Border = PdfPCell.NO_BORDER;
                cell_N.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_N.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_N.CellEvent = new CustomBorder(null, null, null, null);
                Notas.AddCell(cell_N);

                cell_N = new PdfPCell(new Phrase("EN PROCESO DE COBRANZA, SIGNIFICA QUE LA CUOTA SERA DESCONTADA: POR PLANILLA DE HABERES", letra_notas));
                cell_N.Border = PdfPCell.NO_BORDER;
                cell_N.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_N.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell_N.CellEvent = new CustomBorder(null, null, null, null);
                Notas.AddCell(cell_N);

                cell_N = new PdfPCell(new Phrase("", letra_notas));
                cell_N.Border = PdfPCell.NO_BORDER;
                cell_N.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_N.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_N.CellEvent = new CustomBorder(null, null, null, null);
                Notas.AddCell(cell_N);
                ///-
                cell_N = new PdfPCell(new Phrase("", letra_notas));
                cell_N.Border = PdfPCell.NO_BORDER;
                cell_N.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_N.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_N.CellEvent = new CustomBorder(null, null, null, null);
                Notas.AddCell(cell_N);

                cell_N = new PdfPCell(new Phrase("", letra_notas));
                cell_N.Border = PdfPCell.NO_BORDER;
                cell_N.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_N.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_N.CellEvent = new CustomBorder(null, null, null, null);
                Notas.AddCell(cell_N);

                cell_N = new PdfPCell(new Phrase("", letra_notas));
                cell_N.Border = PdfPCell.NO_BORDER;
                cell_N.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_N.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_N.CellEvent = new CustomBorder(null, null, null, null);
                Notas.AddCell(cell_N);

                cell_N = new PdfPCell(new Phrase("EN CASO NO FUERA ASÍ DEBERÁ SER CANCELADA DIRECTAMENTE POR EL DOCENTE", letra_notas));
                cell_N.Border = PdfPCell.NO_BORDER;
                cell_N.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_N.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell_N.CellEvent = new CustomBorder(null, null, null, null);
                Notas.AddCell(cell_N);

                cell_N = new PdfPCell(new Phrase("", letra_notas));
                cell_N.Border = PdfPCell.NO_BORDER;
                cell_N.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_N.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_N.CellEvent = new CustomBorder(null, null, null, null);
                Notas.AddCell(cell_N);
                //--
                cell_N = new PdfPCell(new Phrase("", letra_notas));
                cell_N.Border = PdfPCell.NO_BORDER;
                cell_N.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_N.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_N.CellEvent = new CustomBorder(null, null, null, null);
                Notas.AddCell(cell_N);

                cell_N = new PdfPCell(new Phrase("", letra_notas));
                cell_N.Border = PdfPCell.NO_BORDER;
                cell_N.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_N.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_N.CellEvent = new CustomBorder(null, null, null, null);
                Notas.AddCell(cell_N);

                cell_N = new PdfPCell(new Phrase("-", letra_notas));
                cell_N.Border = PdfPCell.NO_BORDER;
                cell_N.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_N.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_N.CellEvent = new CustomBorder(null, null, null, null);
                Notas.AddCell(cell_N);

                cell_N = new PdfPCell(new Phrase("(D): CUOTAS DIFERIDAS, AL SER PAGADAS SE APLICARÁ LOS INTERESES RESPECTIVOS.", letra_notas));
                cell_N.Border = PdfPCell.NO_BORDER;
                cell_N.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_N.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell_N.CellEvent = new CustomBorder(null, null, null, null);
                Notas.AddCell(cell_N);

                cell_N = new PdfPCell(new Phrase("", letra_notas));
                cell_N.Border = PdfPCell.NO_BORDER;
                cell_N.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_N.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_N.CellEvent = new CustomBorder(null, null, null, null);
                Notas.AddCell(cell_N);
                //--
                cell_N = new PdfPCell(new Phrase("", letra_notas));
                cell_N.Border = PdfPCell.NO_BORDER;
                cell_N.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_N.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_N.CellEvent = new CustomBorder(null, null, null, null);
                Notas.AddCell(cell_N);

                cell_N = new PdfPCell(new Phrase("", letra_notas));
                cell_N.Border = PdfPCell.NO_BORDER;
                cell_N.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_N.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_N.CellEvent = new CustomBorder(null, null, null, null);
                Notas.AddCell(cell_N);

                cell_N = new PdfPCell(new Phrase("", letra_notas));
                cell_N.Border = PdfPCell.NO_BORDER;
                cell_N.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_N.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_N.CellEvent = new CustomBorder(null, null, null, null);
                Notas.AddCell(cell_N);

                cell_N = new PdfPCell(new Phrase(pagoDes, letra_notas));
                cell_N.Border = PdfPCell.NO_BORDER;
                cell_N.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_N.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell_N.CellEvent = new CustomBorder(null, null, null, null);
                Notas.AddCell(cell_N);

                cell_N = new PdfPCell(new Phrase("", letra_notas));
                cell_N.Border = PdfPCell.NO_BORDER;
                cell_N.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_N.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_N.CellEvent = new CustomBorder(null, null, null, null);
                Notas.AddCell(cell_N);
                //--
                cell_N = new PdfPCell(new Phrase("", letra_notas));
                cell_N.Border = PdfPCell.NO_BORDER;
                cell_N.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_N.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_N.CellEvent = new CustomBorder(null, null, null, null);
                Notas.AddCell(cell_N);

                cell_N = new PdfPCell(new Phrase("", letra_notas));
                cell_N.Border = PdfPCell.NO_BORDER;
                cell_N.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_N.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_N.CellEvent = new CustomBorder(null, null, null, null);
                Notas.AddCell(cell_N);

                cell_N = new PdfPCell(new Phrase("", letra_notas));
                cell_N.Border = PdfPCell.NO_BORDER;
                cell_N.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_N.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_N.CellEvent = new CustomBorder(null, null, null, null);
                Notas.AddCell(cell_N);

                cell_N = new PdfPCell(new Phrase("Y/O INTERESES POR PERIODOS DE GRACIA", letra_notas));
                cell_N.Border = PdfPCell.NO_BORDER;
                cell_N.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_N.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell_N.CellEvent = new CustomBorder(null, null, null, null);
                Notas.AddCell(cell_N);

                cell_N = new PdfPCell(new Phrase("", letra_notas));
                cell_N.Border = PdfPCell.NO_BORDER;
                cell_N.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_N.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_N.CellEvent = new CustomBorder(null, null, null, null);
                Notas.AddCell(cell_N);
                //--
                cell_N = new PdfPCell(new Phrase("", letra_notas));
                cell_N.Border = PdfPCell.NO_BORDER;
                cell_N.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_N.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_N.CellEvent = new CustomBorder(null, null, null, solid);
                Notas.AddCell(cell_N);

                cell_N = new PdfPCell(new Phrase("", letra_notas));
                cell_N.Border = PdfPCell.NO_BORDER;
                cell_N.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_N.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_N.CellEvent = new CustomBorder(null, null, null, solid);
                Notas.AddCell(cell_N);

                cell_N = new PdfPCell(new Phrase("-", letra_notas));
                cell_N.Border = PdfPCell.NO_BORDER;
                cell_N.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_N.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_N.CellEvent = new CustomBorder(null, null, null, solid);
                Notas.AddCell(cell_N);

                cell_N = new PdfPCell(new Phrase("INCLUYE INTERÉS EN PROCESO PENDIENTES DE PAGO", letra_notas));
                cell_N.Border = PdfPCell.NO_BORDER;
                cell_N.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_N.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell_N.CellEvent = new CustomBorder(null, null, null, solid);
                cell_N.PaddingBottom = 5;
                Notas.AddCell(cell_N);

                cell_N = new PdfPCell(new Phrase("", letra_notas));
                cell_N.Border = PdfPCell.NO_BORDER;
                cell_N.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_N.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_N.CellEvent = new CustomBorder(null, null, null, solid);
                cell_N.PaddingBottom = 5;
                Notas.AddCell(cell_N);
                              
                document.Add(Notas);


                Paragraph parag = new Paragraph("Otorgado por: " + totales.USUOTORGA + "                                                                                                                  Impreso por: " + cabecera.NOMUSU, letra_normal);
                parag.SpacingAfter = 5;
                parag.Alignment = Element.ALIGN_LEFT;
                document.Add(parag);

                document.Close();
            }
            catch (Exception ex)
            {
                throw ex;
            }

            


            return arrayOutputStream_o;
        }

        

    }
}