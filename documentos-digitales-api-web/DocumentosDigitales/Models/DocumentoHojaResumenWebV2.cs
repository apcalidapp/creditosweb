using iTextSharp.text;
using iTextSharp.text.pdf;
using iTextSharp.text.pdf.draw;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class DocumentoHojaResumenWebV2
    {
        public MemoryStream crearHojaResumen(CreditoEntity credito, List<CronogramaEntity> cronogramas, bool facial = false)
        {
            MemoryStream arrayOutputStream_o = new MemoryStream();
            Document document = new Document(PageSize.A4);
            try
            {
                document.SetMargins(20, 20, 50, 10);
                PdfWriter writer = PdfWriter.GetInstance(document, arrayOutputStream_o);
                writer.PageEvent = new HeaderNAPageEventV2();
                document.Open();

                //BaseColor color_principal=new BaseColor(0, 114, 188);
                Font letra_comunicado = FontFactory.GetFont("Arial", 12F, Font.BOLD);

                float[] columnWidths = { 3, 2, 5 };
                PdfPTable datos = new PdfPTable(columnWidths);
                datos.WidthPercentage = 95f;
                datos.DefaultCell.UseAscender = true;
                datos.DefaultCell.UseDescender = true;

                LineDash solid = new SolidLine();
                solid.setLineaWidth(0.5f);

                Font letra_bold = FontFactory.GetFont("Arial", 11F, Font.BOLD);
                //Font letra_pequena = FontFactory.GetFont("Helvetica", 6F, Font.NORMAL);
                Font letra_normal = FontFactory.GetFont("Arial", 10F, Font.NORMAL);
                Font font_texto_firma = FontFactory.GetFont("Arial", 10F, Font.NORMAL);
                Font font_texto_firma_negrita = FontFactory.GetFont("Arial", 10F, Font.BOLD);

                PdfPCell cell_x = new PdfPCell(new Phrase("HOJA RESUMEN", letra_comunicado));
                cell_x.Border = PdfPCell.NO_BORDER;
                cell_x.Colspan = 3;
                cell_x.FixedHeight = 30;
                cell_x.VerticalAlignment = Element.ALIGN_TOP;
                cell_x.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_x.CellEvent = new CustomBorder(null, null, null, null);
                datos.AddCell(cell_x);

                //datos generales
                PdfPCell cell_11 = new PdfPCell(new Phrase("Datos Generales", letra_bold));
                cell_11.Border = PdfPCell.NO_BORDER;
                cell_11.Colspan = 3;
                cell_11.FixedHeight = 20;
                cell_11.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_11.CellEvent = new CustomBorder(null, null, null, solid);
                datos.AddCell(cell_11);

                PdfPCell cell_41 = new PdfPCell(new Phrase("Docente :  " + credito.ASOAPENOM, letra_normal));
                cell_41.Border = PdfPCell.NO_BORDER;
                cell_41.Colspan = 3;
                cell_41.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_41.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datos.AddCell(cell_41);

                PdfPCell cell_21 = new PdfPCell(new Phrase("Cód. Modular :  " + credito.ASOCODMOD, letra_normal));
                cell_21.Border = PdfPCell.NO_BORDER;
                cell_21.Colspan = 2;
                cell_21.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_21.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datos.AddCell(cell_21);

                PdfPCell cell_22 = new PdfPCell(new Phrase("Tip. Doc. :  " + credito.ASOTIPID+ " - "+ credito.ASOTIPDES, letra_normal));
                cell_22.Border = PdfPCell.NO_BORDER;
                cell_22.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_22.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datos.AddCell(cell_22);

                PdfPCell cell_51 = new PdfPCell(new Phrase("Origen Otorgam :  " + credito.OFICINA, letra_normal));
                cell_51.Border = PdfPCell.NO_BORDER;
                cell_51.Colspan = 2;
                cell_51.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_51.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datos.AddCell(cell_51);

                PdfPCell cell_61 = new PdfPCell(new Phrase("UGEL/DRE :  " + credito.UGEL, letra_normal));
                cell_61.Border = PdfPCell.NO_BORDER;
                cell_61.Colspan = 2;                
                cell_61.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_61.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datos.AddCell(cell_61);

                cell_61 = new PdfPCell(new Phrase("", letra_normal));
                cell_61.Border = PdfPCell.NO_BORDER;
                cell_61.Colspan = 3;
                cell_61.FixedHeight = 15;
                cell_61.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_61.CellEvent = new CustomBorder(null, null, null, null);
                datos.AddCell(cell_61);


                document.Add(datos);

                //periodo de gracia
                float[] columnWidthsPgracia = { 1, 1 };
                PdfPTable datosPgracia = new PdfPTable(columnWidthsPgracia);
                datosPgracia.WidthPercentage = 100f;
                datosPgracia.DefaultCell.UseAscender = true;
                datosPgracia.DefaultCell.UseDescender = true;

                PdfPCell cell_151 = new PdfPCell(new Phrase("Periodo de Gracia", letra_normal));
                cell_151.Border = PdfPCell.NO_BORDER;
                cell_151.Rowspan = 2;
                cell_151.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_151.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosPgracia.AddCell(cell_151);

                PdfPCell cell_152 = new PdfPCell(new Phrase("Meses", letra_normal));
                cell_152.Border = PdfPCell.NO_BORDER;
                cell_152.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_152.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosPgracia.AddCell(cell_152);              

                PdfPCell cell_162 = new PdfPCell(new Phrase("Intereses", letra_normal));
                cell_162.Border = PdfPCell.NO_BORDER;
                cell_162.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_162.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosPgracia.AddCell(cell_162);

                //periodo en proceso
                float[] columnWidthsPproceso = { 1, 1 };
                PdfPTable datosPproceso = new PdfPTable(columnWidthsPproceso);
                datosPproceso.WidthPercentage = 100f;
                datosPproceso.DefaultCell.UseAscender = true;
                datosPproceso.DefaultCell.UseDescender = true;

                PdfPCell cell_171 = new PdfPCell(new Phrase("Periodo en Proceso", letra_normal));
                cell_171.Border = PdfPCell.NO_BORDER;
                cell_171.Rowspan = 2;
                cell_171.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_171.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosPproceso.AddCell(cell_171);

                PdfPCell cell_172 = new PdfPCell(new Phrase("Días", letra_normal));
                cell_172.Border = PdfPCell.NO_BORDER;
                cell_172.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_172.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosPproceso.AddCell(cell_172);

                PdfPCell cell_182 = new PdfPCell(new Phrase("Intereses", letra_normal));
                cell_182.Border = PdfPCell.NO_BORDER;
                cell_182.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_182.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosPproceso.AddCell(cell_182);


                //datos de operaciones
                float[] columnWidthsOpe = { 2.8f, 2.2f, 2.8f, 4.2f };
                PdfPTable datosOpe = new PdfPTable(columnWidthsOpe);
                datosOpe.WidthPercentage = 95f;
                datosOpe.DefaultCell.UseAscender = true;
                datosOpe.DefaultCell.UseDescender = true;                

                PdfPCell cell_71 = new PdfPCell(new Phrase("Datos de la Operación", letra_bold));
                cell_71.Border = PdfPCell.NO_BORDER;
                cell_71.Colspan = 4;
                cell_71.FixedHeight = 20;
                cell_71.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_71.CellEvent = new CustomBorder(null, null, null, solid);
                datosOpe.AddCell(cell_71);

                PdfPCell cell = new PdfPCell(new Phrase("Número de Crédito", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.Rowspan = 2;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell);

                cell = new PdfPCell(new Phrase(credito.CREDID, letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.Rowspan = 2;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell);

                PdfPCell cell_101 = new PdfPCell(new Phrase("Tipo de Crédito", letra_normal));
                cell_101.Border = PdfPCell.NO_BORDER;
                cell_101.VerticalAlignment = Element.ALIGN_LEFT;
                cell_101.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell_101);

                PdfPCell cell_102 = new PdfPCell(new Phrase(credito.TIPO_CREDITO, letra_normal));
                cell_102.Border = PdfPCell.NO_BORDER;
                cell_102.VerticalAlignment = Element.ALIGN_LEFT;                
                cell_102.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell_102);

                PdfPCell cell_111 = new PdfPCell(new Phrase("Tipo de Desembolso", letra_normal));
                cell_111.Border = PdfPCell.NO_BORDER;                
                cell_111.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_111.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell_111);

                PdfPCell cell_112 = new PdfPCell(new Phrase(credito.TIPO_DESEMBOLSO, letra_normal));
                cell_112.Border = PdfPCell.NO_BORDER;
                cell_112.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_112.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell_112);

                PdfPCell cell_91 = new PdfPCell(new Phrase("Fecha de Operación", letra_normal));
                cell_91.Border = PdfPCell.NO_BORDER;
                cell_91.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_91.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell_91);

                PdfPCell cell_92 = new PdfPCell(new Phrase(credito.CREFOTORG, letra_normal));
                cell_92.Border = PdfPCell.NO_BORDER;
                cell_92.VerticalAlignment = Element.ALIGN_LEFT;
                cell_92.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell_92);
                
                PdfPCell cell_241 = new PdfPCell(new Phrase("Tipo de Descuento", letra_normal));
                cell_241.Border = PdfPCell.NO_BORDER;
                cell_241.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_241.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell_241);

                PdfPCell cell_242 = new PdfPCell(new Phrase(credito.FORMA_DESCUENTO, letra_normal));
                cell_242.Border = PdfPCell.NO_BORDER;
                cell_242.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_242.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell_242);

                cell_242 = new PdfPCell(new Phrase("", letra_normal));
                cell_242.Border = PdfPCell.NO_BORDER;
                cell_242.Colspan = 4;
                cell_242.FixedHeight = 15;
                cell_242.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_242.CellEvent = new CustomBorder(null, null, solid, solid);
                datosOpe.AddCell(cell_242);



                cell = new PdfPCell(new Phrase("Monto Otorgado Aprob. (Capital)", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell);

                cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", credito.CREMTOOTOR), letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell);

                if (credito.CODCOMDEU != null)
                {
                    cell = new PdfPCell(new Phrase("Monto Compra de Deuda", letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    datosOpe.AddCell(cell);

                    if (credito.MONCOMDEU != null)
                    {
                        cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", credito.MONCOMDEU), letra_normal));
                        cell.Border = PdfPCell.NO_BORDER;
                        cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                        cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                        datosOpe.AddCell(cell);
                    }
                }

                PdfPCell cell_141 = new PdfPCell(new Phrase("Nro. de Cuotas", letra_normal));
                cell_141.Border = PdfPCell.NO_BORDER;
                cell_141.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_141.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell_141);

                PdfPCell cell_142 = new PdfPCell(new Phrase("" + Convert.ToInt32(credito.CRENUMCUO), letra_normal));
                cell_142.Border = PdfPCell.NO_BORDER;
                cell_142.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_142.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell_142);

                PdfPCell cell_251 = new PdfPCell(new Phrase("Monto Nota de Abono", letra_normal));
                cell_251.Border = PdfPCell.NO_BORDER;
                cell_251.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_251.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell_251);

                PdfPCell cell_252 = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", credito.CREMTONABO), letra_normal));
                cell_252.Border = PdfPCell.NO_BORDER;
                cell_252.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_252.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell_252);

                cell_151 = new PdfPCell(datosPgracia);
                cell_151.Border = PdfPCell.NO_BORDER;
                cell_151.Rowspan = 2;
                cell_151.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_151.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell_151);

                PdfPCell cell_153 = new PdfPCell(new Phrase("" + Convert.ToInt32(credito.MESGRA), letra_normal));
                cell_153.Border = PdfPCell.NO_BORDER;
                cell_153.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_153.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell_153);

                PdfPCell cell_81 = new PdfPCell(new Phrase("Monto Desembolsado", letra_normal));
                cell_81.Border = PdfPCell.NO_BORDER;
                cell_81.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_81.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell_81);

                PdfPCell cell_82 = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", credito.CREMTOGIR), letra_normal));
                cell_82.Border = PdfPCell.NO_BORDER;
                cell_82.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_82.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell_82);

                PdfPCell cell_163 = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", credito.INTERES_PERIODO_GRACIA), letra_normal));
                cell_163.Border = PdfPCell.NO_BORDER;
                cell_163.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_163.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell_163);

                PdfPCell cell_131 = new PdfPCell(new Phrase("Cuota sin Ajuste", letra_normal));
                cell_131.Border = PdfPCell.NO_BORDER;
                cell_131.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_131.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell_131);

                PdfPCell cell_132 = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", credito.CUOTA_SIN_AJUSTE), letra_normal));
                cell_132.Border = PdfPCell.NO_BORDER;
                cell_132.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_132.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell_132);

                cell_151 = new PdfPCell(datosPproceso);
                cell_151.Border = PdfPCell.NO_BORDER;
                cell_151.Rowspan = 2;
                cell_151.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_151.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell_151);

                PdfPCell cell_173 = new PdfPCell(new Phrase("" + Convert.ToInt32(credito.DIAS_MES_PROCESO), letra_normal));
                cell_173.Border = PdfPCell.NO_BORDER;
                cell_173.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_173.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell_173);

                PdfPCell cell_191 = new PdfPCell(new Phrase("Cuota Total", letra_normal));
                cell_191.Border = PdfPCell.NO_BORDER;
                cell_191.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_191.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell_191);

                PdfPCell cell_192 = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", credito.CRECUOTA), letra_normal));
                cell_192.Border = PdfPCell.NO_BORDER;
                cell_192.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_192.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell_192);

                cell_163 = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", credito.INTERES_PERIODO_PROCESO), letra_normal));
                cell_163.Border = PdfPCell.NO_BORDER;
                cell_163.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_163.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell_163);


                if (credito.CODCOMDEU != null)
                {
                    cell_191 = new PdfPCell(new Phrase("", letra_normal));
                    cell_191.Border = PdfPCell.NO_BORDER;
                    cell_191.Colspan = 2;
                    cell_191.VerticalAlignment = Element.ALIGN_MIDDLE;
                    cell_191.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    datosOpe.AddCell(cell_191);
                }

                cell_242 = new PdfPCell(new Phrase("", letra_normal));
                cell_242.Border = PdfPCell.NO_BORDER;
                cell_242.Colspan = 4;
                cell_242.FixedHeight = 15;
                cell_242.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_242.CellEvent = new CustomBorder(null, null, solid, solid);
                datosOpe.AddCell(cell_242);



                cell = new PdfPCell(new Phrase("Tasa de Interés Mensual", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell);

                cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", credito.CREINTERES) + " %", letra_normal));
                //cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", credito.TASINTTAR) + " %", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell);

                PdfPCell cell_221 = new PdfPCell(new Phrase("Tasa Comisión Única (G. Adm.% + FSC%)", letra_normal));
                cell_221.Border = PdfPCell.NO_BORDER;
                cell_221.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_221.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell_221);

                PdfPCell cell_222 = new PdfPCell(new Phrase(string.Format("{0:#,##0.000}", credito.CREDFLAT) + " %", letra_normal));
                cell_222.Border = PdfPCell.NO_BORDER;
                cell_222.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_222.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell_222);

                PdfPCell cell_201 = new PdfPCell(new Phrase("Tasa Efectiva Anual (TEA)", letra_normal));
                cell_201.Border = PdfPCell.NO_BORDER;
                cell_201.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_201.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell_201);

                PdfPCell cell_202 = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", credito.TEA) + " %", letra_normal));
                cell_202.Border = PdfPCell.NO_BORDER;
                cell_202.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_202.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell_202);

                PdfPCell cell_231 = new PdfPCell(new Phrase("Tasa Fondo Desgravamen", letra_normal));
                cell_231.Border = PdfPCell.NO_BORDER;
                cell_231.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_231.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell_231);

                PdfPCell cell_232 = new PdfPCell(new Phrase(string.Format("{0:#,##0.000}", credito.TASFONDES) + " %", letra_normal));
                cell_232.Border = PdfPCell.NO_BORDER;
                cell_232.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_232.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell_232);

                PdfPCell cell_211 = new PdfPCell(new Phrase("Tasa Costo Efectiva Anual (TCEA)", letra_normal));
                cell_211.Border = PdfPCell.NO_BORDER;
                cell_211.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_211.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell_211);

                PdfPCell cell_212 = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", credito.TCEA) + " %", letra_normal));
                cell_212.Border = PdfPCell.NO_BORDER;
                cell_212.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell_212.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell_212);

                cell = new PdfPCell(new Phrase("Cuenta de Ahorro Sueldo", letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell);

                //Font fontsizeCuentas = (credito.TIPDESEID.Equals("20") ? letra_pequena : letra_normal);
                String cuentas = credito.ASONCTA + (credito.TIPDESEID.Equals("20") ? (" - " + credito.ASOCCI) : "");
                cell = new PdfPCell(new Phrase(cuentas, letra_normal));
                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                datosOpe.AddCell(cell);


                document.Add(datosOpe);
                                              

                float[] widths = { 0.2f, 6 };
                PdfPTable table_texto = new PdfPTable(widths);
                table_texto.WidthPercentage = 95f;
                table_texto.DefaultCell.UseAscender = true;
                table_texto.DefaultCell.UseDescender = true;
                table_texto.SpacingBefore = 20;
                table_texto.SpacingAfter = 2;

                PdfPCell cell_1_2 = new PdfPCell(new Phrase("CONDICIONES GENERALES", letra_bold));
                cell_1_2.Border = PdfPCell.NO_BORDER;
                cell_1_2.Colspan = 2;
                cell_1_2.VerticalAlignment = Element.ALIGN_TOP;
                cell_1_2.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_1_2.CellEvent = new CustomBorder(null, null, null, null);
                table_texto.AddCell(cell_1_2);

                cell_1_2 = new PdfPCell(new Phrase("", letra_comunicado));
                cell_1_2.Border = PdfPCell.NO_BORDER;
                cell_1_2.FixedHeight = 15;
                cell_1_2.Colspan = 2;
                cell_1_2.VerticalAlignment = Element.ALIGN_TOP;
                cell_1_2.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_1_2.CellEvent = new CustomBorder(null, null, null, null);
                table_texto.AddCell(cell_1_2);

                string text = "";
                PdfPCell cell_1_1 = new PdfPCell(new Phrase("a.", letra_normal));
                cell_1_1.Border = PdfPCell.NO_BORDER;
                cell_1_1.Padding = 0;
                cell_1_1.VerticalAlignment = Element.ALIGN_TOP;
                cell_1_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_1_1.CellEvent = new CustomBorder(null, null, null, null);
                table_texto.AddCell(cell_1_1);

                text = "" +
                "El desembolso en cheque de gerencia, abono  en  cuenta de ahorros " +
                "y/o giro bancario se efectuará en las entidades autorizadas y dentro " +
                "del plazo máximo de tres días útiles siguientes de haber sido ingresado " +
                "al sistema de la Derrama.";
                cell_1_2 = new PdfPCell(new Phrase(text, letra_normal));
                cell_1_2.Border = PdfPCell.NO_BORDER;
                cell_1_2.Padding = 0;
                cell_1_2.VerticalAlignment = Element.ALIGN_TOP;
                cell_1_2.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell_1_2.CellEvent = new CustomBorder(null, null, null, null);
                table_texto.AddCell(cell_1_2);

                PdfPCell cell_2_1 = new PdfPCell(new Phrase("b.", letra_normal));
                cell_2_1.Border = PdfPCell.NO_BORDER;
                cell_2_1.Padding = 0;
                cell_2_1.VerticalAlignment = Element.ALIGN_TOP;
                cell_2_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_2_1.CellEvent = new CustomBorder(null, null, null, null);
                table_texto.AddCell(cell_2_1);
                text = "" +
                "El crédito otorgado generará un interés compensatorio anual y el cobro " +
                "de las comisiones y gastos establecidos en el contrato de crédito.";
                PdfPCell cell_2_2 = new PdfPCell(new Phrase(text, letra_normal));
                cell_2_2.Border = PdfPCell.NO_BORDER;
                cell_2_2.Padding = 0;
                cell_2_2.VerticalAlignment = Element.ALIGN_TOP;
                cell_2_2.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell_2_2.CellEvent = new CustomBorder(null, null, null, null);
                table_texto.AddCell(cell_2_2);

                PdfPCell cell_3_1 = new PdfPCell(new Phrase("c.", letra_normal));
                cell_3_1.Border = PdfPCell.NO_BORDER;
                cell_3_1.Padding = 0;
                cell_3_1.VerticalAlignment = Element.ALIGN_TOP;
                cell_3_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_3_1.CellEvent = new CustomBorder(null, null, null, null);
                table_texto.AddCell(cell_3_1);
                text = "" +
                "El docente autoriza a Derrama a efectuar la cobranza mensual de las " +
                "cuotas fijadas en el calendario de pagos, mediante descuento por " +
                "planilla única de remuneraciones.";
                PdfPCell cell_3_2 = new PdfPCell(new Phrase(text, letra_normal));
                cell_3_2.Border = PdfPCell.NO_BORDER;
                cell_3_2.Padding = 0;
                cell_3_2.VerticalAlignment = Element.ALIGN_TOP;
                cell_3_2.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell_3_2.CellEvent = new CustomBorder(null, null, null, null);
                table_texto.AddCell(cell_3_2);

                PdfPCell cell_4_1 = new PdfPCell(new Phrase("d.", letra_normal));
                cell_4_1.Border = PdfPCell.NO_BORDER;
                cell_4_1.Padding = 0;
                cell_4_1.VerticalAlignment = Element.ALIGN_TOP;
                cell_4_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_4_1.CellEvent = new CustomBorder(null, null, null, null);
                table_texto.AddCell(cell_4_1);
                text = "" +
                "De no efectuarse la cobranza,el docente deberá pagar la(s) cuota(s) " +
                "vencida(s) en la Derrama, ya sea en la Sede Central o en las Oficinas " +
                "Desconcentradas a nivel nacional, o a través del Banco de Crédito " +
                "(Cuenta Recaudadora N° 193-1405628-0-61), indicando el N° de DNI " +
                "del docente.";
                PdfPCell cell_4_2 = new PdfPCell(new Phrase(text, letra_normal));
                cell_4_2.Border = PdfPCell.NO_BORDER;
                cell_4_2.Padding = 0;
                cell_4_2.VerticalAlignment = Element.ALIGN_TOP;
                cell_4_2.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell_4_2.CellEvent = new CustomBorder(null, null, null, null);
                table_texto.AddCell(cell_4_2);

                PdfPCell cell_5_1 = new PdfPCell(new Phrase("e.", letra_normal));
                cell_5_1.Border = PdfPCell.NO_BORDER;
                cell_5_1.Padding = 0;
                cell_5_1.VerticalAlignment = Element.ALIGN_TOP;
                cell_5_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_5_1.CellEvent = new CustomBorder(null, null, null, null);
                table_texto.AddCell(cell_5_1);
                text = "" +
                "De producirse un atraso en el pago de una o más cuotas, Derrama " +
                "podrá dar por vencidos todos los plazos y proceder al cobro del íntegro " +
                "de los adeudados,pudiendo disponer el llenado y la ejecución del " +
                "pagaré incompleto suscrito y entregado por el docente al momento de " +
                "la firma del contrato de crédito.";
                PdfPCell cell_5_2 = new PdfPCell(new Phrase(text, letra_normal));
                cell_5_2.Border = PdfPCell.NO_BORDER;
                cell_5_2.Padding = 0;
                cell_5_2.VerticalAlignment = Element.ALIGN_TOP;
                cell_5_2.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell_5_2.CellEvent = new CustomBorder(null, null, null, null);
                table_texto.AddCell(cell_5_2);

                PdfPCell cell_6_1 = new PdfPCell(new Phrase("f.", letra_normal));
                cell_6_1.Border = PdfPCell.NO_BORDER;
                cell_6_1.Padding = 0;
                cell_6_1.VerticalAlignment = Element.ALIGN_TOP;
                cell_6_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_6_1.CellEvent = new CustomBorder(null, null, null, null);
                table_texto.AddCell(cell_6_1);
                text = "" +
                 "El docente podrá efectuar pagos anticipados de las cuotas del crédito " +
                "y/o podrá solicitar la cancelación del saldo total adeudado. En ambos " +
                "casos se excluirán los intereses,liquidándose el capital,gastos y " +
                "comisiones.";
                PdfPCell cell_6_2 = new PdfPCell(new Phrase(text, letra_normal));
                cell_6_2.Border = PdfPCell.NO_BORDER;
                cell_6_2.Padding = 0;
                cell_6_2.VerticalAlignment = Element.ALIGN_TOP;
                cell_6_2.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell_6_2.CellEvent = new CustomBorder(null, null, null, null);
                table_texto.AddCell(cell_6_2);

                PdfPCell cell_7_1 = new PdfPCell(new Phrase("g.", letra_normal));
                cell_7_1.Border = PdfPCell.NO_BORDER;
                cell_7_1.Padding = 0;
                cell_7_1.VerticalAlignment = Element.ALIGN_TOP;
                cell_7_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_7_1.CellEvent = new CustomBorder(null, null, null, null);
                table_texto.AddCell(cell_7_1);
                text = "" +
                "El docente podrá desistir del crédito,    comunicando su decisión por " +
                "escrito a Derrama, antes que se haya emitido la orden de desembolso. " +
                "Toda devolución luego de ocurrido el desembolso,    se considerará " +
                "como pago anticipado.";
                PdfPCell cell_8_2 = new PdfPCell(new Phrase(text, letra_normal));
                cell_8_2.Border = PdfPCell.NO_BORDER;
                cell_8_2.Padding = 0;
                cell_8_2.VerticalAlignment = Element.ALIGN_TOP;
                cell_8_2.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell_8_2.CellEvent = new CustomBorder(null, null, null, null);
                table_texto.AddCell(cell_8_2);

                PdfPCell cell_9_1 = new PdfPCell(new Phrase("h.", letra_normal));
                cell_9_1.Border = PdfPCell.NO_BORDER;
                cell_9_1.Padding = 0;
                cell_9_1.VerticalAlignment = Element.ALIGN_TOP;
                cell_9_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_9_1.CellEvent = new CustomBorder(null, null, null, null);
                table_texto.AddCell(cell_9_1);
                text = "" +
                "En caso de incumplimiento de pago, por parte del docente, el garante " +
                "solidariamente asumirá el pago de la deuda.";
                PdfPCell cell_9_2 = new PdfPCell(new Phrase(text, letra_normal));
                cell_9_2.Border = PdfPCell.NO_BORDER;
                cell_9_2.Padding = 0;
                cell_9_2.VerticalAlignment = Element.ALIGN_TOP;
                cell_9_2.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell_9_2.CellEvent = new CustomBorder(null, null, null, null);
                table_texto.AddCell(cell_9_2);

                PdfPCell cell_10_1 = new PdfPCell(new Phrase("i.", letra_normal));
                cell_10_1.Border = PdfPCell.NO_BORDER;
                cell_10_1.Padding = 0;
                cell_10_1.VerticalAlignment = Element.ALIGN_TOP;
                cell_10_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_10_1.CellEvent = new CustomBorder(null, null, null, null);
                table_texto.AddCell(cell_10_1);
                text = "" +
                "En caso el docente mantenga un crédito anterior vigente, el monto de " +
                "la nota de abono  corresponde a la  amortización del  total de cuotas " +
                "pendientes del crédito anterior con los intereses deducidos, sin incluir " +
                "cuotas en  proceso  de  cobranza;   el total de comisiones  y  gastos " +
                "pendiente  de  pago  y  el  total de cuotas vencidas  (de ser el caso); " +
                "calculado a la fecha de desembolso.";
                PdfPCell cell_10_2 = new PdfPCell(new Phrase(text, letra_normal));
                cell_10_2.Border = PdfPCell.NO_BORDER;
                cell_10_2.Padding = 0;
                cell_10_2.VerticalAlignment = Element.ALIGN_TOP;
                cell_10_2.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell_10_2.CellEvent = new CustomBorder(null, null, null, null);
                table_texto.AddCell(cell_10_2);

                cell_10_1 = new PdfPCell(new Phrase("j.", letra_normal));
                cell_10_1.Border = PdfPCell.NO_BORDER;
                cell_10_1.Padding = 0;
                cell_10_1.VerticalAlignment = Element.ALIGN_TOP;
                cell_10_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_10_1.CellEvent = new CustomBorder(null, null, null, null);
                table_texto.AddCell(cell_10_1);
                text = "" +
                "El interés en proceso corresponde a los generados por el capital por los días transcurridos " +
                "desde la fecha de desembolso hasta la fecha de inicio del cronograma.";
                cell_10_2 = new PdfPCell(new Phrase(text, letra_normal));
                cell_10_2.Border = PdfPCell.NO_BORDER;
                cell_10_2.Padding = 0;
                cell_10_2.VerticalAlignment = Element.ALIGN_TOP;
                cell_10_2.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell_10_2.CellEvent = new CustomBorder(null, null, null, null);
                table_texto.AddCell(cell_10_2);
                              

                cell_10_1 = new PdfPCell(new Phrase("k.", letra_normal));
                cell_10_1.Border = PdfPCell.NO_BORDER;
                cell_10_1.Padding = 0;
                cell_10_1.VerticalAlignment = Element.ALIGN_TOP;
                cell_10_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_10_1.CellEvent = new CustomBorder(null, null, null, null);
                table_texto.AddCell(cell_10_1);
                text = "" +
                "Para la celebración del presente contrato entre el docente y Derrama la firma puede ser hecha " +
                "de forma física, virtual, electrónica, digital o voz teniendo validez según la legislación vigente.";
                cell_10_2 = new PdfPCell(new Phrase(text, letra_normal));
                cell_10_2.Border = PdfPCell.NO_BORDER;
                cell_10_2.Padding = 0;
                cell_10_2.VerticalAlignment = Element.ALIGN_TOP;
                cell_10_2.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell_10_2.CellEvent = new CustomBorder(null, null, null, null);
                table_texto.AddCell(cell_10_2);


                /*cell_10_1 = new PdfPCell(new Phrase("l.", letra_normal));
                cell_10_1.Border = PdfPCell.NO_BORDER;
                cell_10_1.Padding = 0;
                cell_10_1.VerticalAlignment = Element.ALIGN_TOP;
                cell_10_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_10_1.CellEvent = new CustomBorder(null, null, null, null);
                table_texto.AddCell(cell_10_1);
                text = "" +
                "La tasa de interés mensual considera mes de 30 días. La TEA se calcula en base a un año de 365 días.";
                cell_10_2 = new PdfPCell(new Phrase(text, letra_normal));
                cell_10_2.Border = PdfPCell.NO_BORDER;
                cell_10_2.Padding = 0;
                cell_10_2.VerticalAlignment = Element.ALIGN_TOP;
                cell_10_2.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell_10_2.CellEvent = new CustomBorder(null, null, null, null);
                table_texto.AddCell(cell_10_2);*/

                cell_10_1 = new PdfPCell(new Phrase("l.", letra_normal));
                cell_10_1.Border = PdfPCell.NO_BORDER;
                cell_10_1.Padding = 0;
                cell_10_1.VerticalAlignment = Element.ALIGN_TOP;
                cell_10_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_10_1.CellEvent = new CustomBorder(null, null, null, null);
                table_texto.AddCell(cell_10_1);
                text = "" +
                "El número de cuenta del Banco de la Nación y el código CCI han sido registrados y validados por el docente en la plataforma digital. La Derrama Magisterial queda liberada de responsabilidad por cualquier incoveniente, retraso o inexactitud en el pago, debido a deficiencias o errores en la información proporcionada por el docente.";
                cell_10_2 = new PdfPCell(new Phrase(text, letra_normal));
                cell_10_2.Border = PdfPCell.NO_BORDER;
                cell_10_2.Padding = 0;
                cell_10_2.VerticalAlignment = Element.ALIGN_TOP;
                cell_10_2.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell_10_2.CellEvent = new CustomBorder(null, null, null, null);
                table_texto.AddCell(cell_10_2);

                PdfPCell cell_11_1 = new PdfPCell(new Phrase("\n Declaro tener conocimiento del íntegro de los términos y condiciones del contrato y la presente Hoja Resumen.", letra_normal));
                cell_11_1.Border = PdfPCell.NO_BORDER;
                cell_11_1.VerticalAlignment = Element.ALIGN_TOP;
                cell_11_1.CellEvent = new CustomBorder(null, null, null, null);
                cell_11_1.Colspan = 2;
                cell_11_1.PaddingTop = 2;
                table_texto.AddCell(cell_11_1);


                cell_10_1 = new PdfPCell(new Phrase(" ", letra_normal));
                cell_10_1.Border = PdfPCell.NO_BORDER;
                cell_10_1.Padding = 0;
                cell_10_1.VerticalAlignment = Element.ALIGN_TOP;
                cell_10_1.HorizontalAlignment = Element.ALIGN_LEFT;
                cell_10_1.CellEvent = new CustomBorder(null, null, null, null);
                table_texto.AddCell(cell_10_1);
                text = " ";
                cell_10_2 = new PdfPCell(new Phrase(text, letra_normal));
                cell_10_2.Border = PdfPCell.NO_BORDER;
                cell_10_2.Padding = 0;
                cell_10_2.VerticalAlignment = Element.ALIGN_TOP;
                cell_10_2.HorizontalAlignment = Element.ALIGN_JUSTIFIED;
                cell_10_2.CellEvent = new CustomBorder(null, null, null, null);
                table_texto.AddCell(cell_10_2);


                document.Add(table_texto);


                //cronograma
                Paragraph parrafo = new Paragraph("CRONOGRAMA", letra_bold);
                parrafo.Alignment = Element.ALIGN_CENTER;
                if (credito.CODCOMDEU != null)
                    parrafo.SpacingBefore = 30;
                else
                    parrafo.SpacingBefore = 40;
                //parrafo.SpacingAfter = 15;
                document.Add(parrafo);


                float[] widths_cr = { 1.1f, 3.7f, 4, 4, 4, 3.2f, 4 };
                PdfPTable cronograma = null;

                decimal CREAMORT = 0;
                decimal CREINTERES = 0;
                decimal MONPACDESGRAV = 0;
                decimal CREFLAT = 0;
                decimal CREMTO = 0;
                decimal INTCOMP = 0;
                decimal INT_FIN_PAC_IP = 0;
                bool q = true;
                for (int i = 0; i < cronogramas.Count; i++)
                {
                    if (q)
                    {

                        cronograma = new PdfPTable(widths_cr);
                        cronograma.WidthPercentage = 95f;
                        cronograma.DefaultCell.UseAscender = true;
                        cronograma.DefaultCell.UseDescender = true;
                        cronograma.SpacingAfter = 50;

                        PdfPCell cell_c_1_1 = new PdfPCell(new Phrase("N°", letra_normal));
                        cell_c_1_1.Border = PdfPCell.NO_BORDER;
                        cell_c_1_1.VerticalAlignment = Element.ALIGN_TOP;
                        cell_c_1_1.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_c_1_1.CellEvent = new CustomBorder(solid, solid, solid, solid);
                        cronograma.AddCell(cell_c_1_1);

                        PdfPCell cell_c_1_2 = new PdfPCell(new Phrase("Fec.Ven.", letra_normal));
                        cell_c_1_2.Border = PdfPCell.NO_BORDER;
                        cell_c_1_2.VerticalAlignment = Element.ALIGN_TOP;
                        cell_c_1_2.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_c_1_2.CellEvent = new CustomBorder(solid, solid, solid, solid);
                        cronograma.AddCell(cell_c_1_2);

                        PdfPCell cell_c_1_3 = new PdfPCell(new Phrase("Capital", letra_normal));
                        cell_c_1_3.Border = PdfPCell.NO_BORDER;
                        cell_c_1_3.VerticalAlignment = Element.ALIGN_TOP;
                        cell_c_1_3.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_c_1_3.CellEvent = new CustomBorder(solid, solid, solid, solid);
                        cronograma.AddCell(cell_c_1_3);

                        PdfPCell cell_c_1_4 = new PdfPCell(new Phrase("Interés", letra_normal));
                        cell_c_1_4.Border = PdfPCell.NO_BORDER;
                        cell_c_1_4.VerticalAlignment = Element.ALIGN_TOP;
                        cell_c_1_4.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_c_1_4.CellEvent = new CustomBorder(solid, solid, solid, solid);
                        cronograma.AddCell(cell_c_1_4);
                        
                        PdfPCell cell_c_1_5 = new PdfPCell(new Phrase("Fondo Desgrav.", letra_normal));
                        cell_c_1_5.Border = PdfPCell.NO_BORDER;
                        cell_c_1_5.VerticalAlignment = Element.ALIGN_TOP;
                        cell_c_1_5.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_c_1_5.CellEvent = new CustomBorder(solid, solid, solid, solid);
                        cronograma.AddCell(cell_c_1_5);

                        PdfPCell cell_c_1_6 = new PdfPCell(new Phrase("Comisión", letra_normal));
                        cell_c_1_6.Border = PdfPCell.NO_BORDER;
                        cell_c_1_6.VerticalAlignment = Element.ALIGN_TOP;
                        cell_c_1_6.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_c_1_6.CellEvent = new CustomBorder(solid, solid, solid, solid);
                        cronograma.AddCell(cell_c_1_6);

                        PdfPCell cell_c_1_7 = new PdfPCell(new Phrase("Cuota", letra_normal));
                        cell_c_1_7.Border = PdfPCell.NO_BORDER;
                        cell_c_1_7.VerticalAlignment = Element.ALIGN_TOP;
                        cell_c_1_7.HorizontalAlignment = Element.ALIGN_CENTER;
                        cell_c_1_7.CellEvent = new CustomBorder(solid, solid, solid, solid);
                        cronograma.AddCell(cell_c_1_7);
                        q = false;
                    }

                    CronogramaEntity obj = cronogramas[i];
                    string numcuo = "" + Convert.ToInt32(obj.CRECUOTA);
                    string fecven = obj.CREFVEN;
                    string capital = string.Format("{0:#,##0.00}", obj.CREAMORT);
                    string interes = string.Format("{0:#,##0.00}", obj.CREINTERES);
                    //string icom=string.Format("{0:#,##0.00}",obj.getInteres().subtract(obj.getInt_fin_pac_ip()));
                    //string ipro=string.Format("{0:#,##0.00}",obj.getInt_fin_pac_ip());
                    string desgrva = string.Format("{0:#,##0.00}", obj.MONPACDESGRAV);
                    string comision = string.Format("{0:#,##0.00}", obj.CREFLAT);
                    string cuota = string.Format("{0:#,##0.00}", obj.CREMTO);

                    CREAMORT = CREAMORT + obj.CREAMORT;
                    CREINTERES = CREINTERES + obj.CREINTERES;
                    MONPACDESGRAV = MONPACDESGRAV + obj.MONPACDESGRAV;
                    CREFLAT = CREFLAT + obj.CREFLAT;
                    CREMTO = CREMTO + obj.CREMTO;
                    INTCOMP = INTCOMP + obj.CREINTERES - obj.INT_FIN_PAC_IP;
                    INT_FIN_PAC_IP = INT_FIN_PAC_IP + obj.INT_FIN_PAC_IP;

                    cell = new PdfPCell(new Phrase(numcuo, letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.PaddingRight = 1;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(solid, solid, null, null);
                    cronograma.AddCell(cell);

                    PdfPCell cell_c_2_2 = new PdfPCell(new Phrase(fecven, letra_normal));
                    cell_c_2_2.Border = PdfPCell.NO_BORDER;
                    cell_c_2_2.VerticalAlignment = Element.ALIGN_TOP;
                    cell_c_2_2.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell_c_2_2.PaddingTop = 0;
                    cell_c_2_2.CellEvent = new CustomBorder(solid, solid, null, null);
                    cronograma.AddCell(cell_c_2_2);

                    cell = new PdfPCell(new Phrase(capital, letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.PaddingRight = 3;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(solid, solid, null, null);
                    cronograma.AddCell(cell);

                    cell = new PdfPCell(new Phrase(interes, letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.PaddingRight = 3;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(solid, solid, null, null);
                    cronograma.AddCell(cell);
                  

                    cell = new PdfPCell(new Phrase(desgrva, letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.PaddingRight = 3;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(solid, solid, null, null);
                    cronograma.AddCell(cell);

                    cell = new PdfPCell(new Phrase(comision, letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.PaddingRight = 3;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(solid, solid, null, null);
                    cronograma.AddCell(cell);

                    cell = new PdfPCell(new Phrase(cuota, letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_TOP;
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.PaddingRight = 3;
                    cell.PaddingTop = 0;
                    cell.CellEvent = new CustomBorder(solid, solid, null, null);
                    cronograma.AddCell(cell);
                }

                PdfPCell cell_c_2_1 = new PdfPCell(new Phrase("TOTAL ", letra_normal));
                cell_c_2_1.Border = PdfPCell.NO_BORDER;
                cell_c_2_1.VerticalAlignment = Element.ALIGN_TOP;
                cell_c_2_1.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_c_2_1.PaddingRight = 1;
                cell_c_2_1.PaddingTop = 0;
                cell_c_2_1.Colspan = 2;
                cell_c_2_1.CellEvent = new CustomBorder(solid, solid, solid, solid);
                cell_c_2_1.FixedHeight = 15;
                cronograma.AddCell(cell_c_2_1);

                PdfPCell cell_c_2_3 = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", CREAMORT), letra_normal));
                cell_c_2_3.Border = PdfPCell.NO_BORDER;
                cell_c_2_3.VerticalAlignment = Element.ALIGN_TOP;
                cell_c_2_3.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_c_2_3.PaddingRight = 3;
                cell_c_2_3.PaddingTop = 0;
                cell_c_2_3.CellEvent = new CustomBorder(solid, solid, solid, solid);
                cell_c_2_3.FixedHeight = 15;
                cronograma.AddCell(cell_c_2_3);

                PdfPCell cell_c_2_4 = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", CREINTERES), letra_normal));
                cell_c_2_4.Border = PdfPCell.NO_BORDER;
                cell_c_2_4.VerticalAlignment = Element.ALIGN_TOP;
                cell_c_2_4.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_c_2_4.PaddingRight = 3;
                cell_c_2_4.PaddingTop = 0;
                cell_c_2_4.CellEvent = new CustomBorder(solid, solid, solid, solid);
                cell_c_2_4.FixedHeight = 15;
                cronograma.AddCell(cell_c_2_4);
               
                PdfPCell cell_c_2_5 = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", MONPACDESGRAV), letra_normal));
                cell_c_2_5.Border = PdfPCell.NO_BORDER;
                cell_c_2_5.VerticalAlignment = Element.ALIGN_TOP;
                cell_c_2_5.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_c_2_5.PaddingRight = 3;
                cell_c_2_5.PaddingTop = 0;
                cell_c_2_5.CellEvent = new CustomBorder(solid, solid, solid, solid);
                cell_c_2_5.FixedHeight = 15;
                cronograma.AddCell(cell_c_2_5);

                PdfPCell cell_c_2_6 = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", CREFLAT), letra_normal));
                cell_c_2_6.Border = PdfPCell.NO_BORDER;
                cell_c_2_6.VerticalAlignment = Element.ALIGN_TOP;
                cell_c_2_6.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_c_2_6.PaddingRight = 3;
                cell_c_2_6.PaddingTop = 0;
                cell_c_2_6.CellEvent = new CustomBorder(solid, solid, solid, solid);
                cell_c_2_6.FixedHeight = 15;
                cronograma.AddCell(cell_c_2_6);

                PdfPCell cell_c_2_7 = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", CREMTO), letra_normal));
                cell_c_2_7.Border = PdfPCell.NO_BORDER;
                cell_c_2_7.VerticalAlignment = Element.ALIGN_TOP;
                cell_c_2_7.HorizontalAlignment = Element.ALIGN_RIGHT;
                cell_c_2_7.PaddingRight = 3;
                cell_c_2_7.PaddingTop = 0;
                cell_c_2_7.CellEvent = new CustomBorder(solid, solid, solid, solid);
                cell_c_2_7.FixedHeight = 15;
                cronograma.AddCell(cell_c_2_7);

                cell_c_2_1 = new PdfPCell();
                cell_c_2_1.Border = PdfPCell.NO_BORDER;
                cell_c_2_1.VerticalAlignment = Element.ALIGN_TOP;
                cell_c_2_1.HorizontalAlignment = Element.ALIGN_CENTER;
                cell_c_2_1.Colspan = (9);
                cronograma.AddCell(cell_c_2_1);


                document.Add(cronograma);


                float[] columnWidthsF = { 2, 0.5f, 2 };
                PdfPTable table = new PdfPTable(columnWidthsF);
                table.WidthPercentage = 95f;
                table.DefaultCell.UseAscender = true;
                table.DefaultCell.UseDescender = true;
                //table.SpacingBefore = 25;

                if (!facial)
                {
                    cell = new PdfPCell();
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_CENTER;
                    cell.HorizontalAlignment = Element.ALIGN_RIGHT;
                    cell.FixedHeight = 55;
                    cell.CellEvent = new CustomBorder(null, null, null, solid);
                    table.AddCell(cell);
                }
                else
                {
                    Image image = Image.GetInstance(credito.FOTO);
                    image.ScaleToFit(50, 200);

                    float[] column_widths = { 3, 1 };
                    PdfPTable table_imagen = new PdfPTable(column_widths);
                    table_imagen.WidthPercentage = 100f;
                    table_imagen.DefaultCell.UseAscender = true;
                    table_imagen.DefaultCell.UseDescender = true;

                    cell = new PdfPCell(new Phrase("FIRMA ELECTRÓNICA", font_texto_firma_negrita));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, null, solid, null);
                    table_imagen.AddCell(cell);

                    cell = new PdfPCell(image);
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, solid, solid, solid);
                    cell.Rowspan = 5;
                    cell.Padding = 2;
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
                    cell.VerticalAlignment = Element.ALIGN_CENTER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.CellEvent = new CustomBorder(null, null, null, solid);
                    table.AddCell(cell);
                }

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                table.AddCell(cell);

                if (credito.TIPOCANAL == 3 || credito.TIPOCANAL == 4)
                {
                    Image imageX = null;
                    if (credito.FIRMA_DIG_GG != null)
                    {
                        imageX = Image.GetInstance(credito.FIRMA_DIG_GG);
                        imageX.ScaleToFit(200, 50);
                        cell = new PdfPCell(imageX);
                    }
                    else
                    {
                        cell = new PdfPCell();
                    }
                }
                else
                {
                    Image imageX = null;
                    if (credito.FIRMADIGN3 != null)
                    {
                        imageX = Image.GetInstance(credito.FIRMADIGN3);
                        imageX.ScaleToFit(200, 50);
                        cell = new PdfPCell(imageX);
                    }
                    else
                    {
                        cell = new PdfPCell();
                    }
                }

                cell.Border = PdfPCell.NO_BORDER;
                cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                cell.HorizontalAlignment = Element.ALIGN_CENTER;
                //cell.addElement(image);
                cell.CellEvent = new CustomBorder(null, null, null, solid);
                cell.FixedHeight = 60;
                table.AddCell(cell);
                if (!facial)
                {
                    cell = new PdfPCell(new Phrase("Firma y Huella\n" + credito.ASOAPENOM + "\nDNI: " + credito.ASODNI, letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_CENTER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    table.AddCell(cell);
                }
                else
                {
                    cell = new PdfPCell(new Phrase("FIRMA DEL QUE AUTORIZA", letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_CENTER;
                    table.AddCell(cell);
                }

                cell = new PdfPCell();
                cell.Border = PdfPCell.NO_BORDER;
                table.AddCell(cell);

                if (credito.TIPOCANAL == 3 || credito.TIPOCANAL == 4)
                {
                    //cell = new PdfPCell(new Phrase("DERRAMA MAGISTERIAL\nDNI: " + credito.GG_DNI, letra_normal));
                    cell = new PdfPCell(new Phrase("V°B° del Rep. de la Entidad", letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_CENTER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    table.AddCell(cell);
                }
                else
                {
                    cell = new PdfPCell(new Phrase(credito.NOMBRE_USUARIO_AUT + "\nFecha y hora: " + credito.FECAUTCRE, letra_normal));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_CENTER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    table.AddCell(cell);
                }

                document.Add(table);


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