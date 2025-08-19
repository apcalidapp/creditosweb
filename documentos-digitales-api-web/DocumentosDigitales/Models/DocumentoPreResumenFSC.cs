using iTextSharp.text;
using iTextSharp.text.pdf;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web;
using System.Web.UI.WebControls;

namespace DocumentosDigitales.Models
{
    public class DocumentoPreResumenFSC: DocumentoGenerico
    {
        public MemoryStream crear(List<ResumenReporteFsc> data) {
            MemoryStream outputStream = new MemoryStream();
            Document document = new Document(PageSize.A4);

            Font fontCellHeader = FontFactory.GetFont("Helvetica", 9F, Font.NORMAL);
            Font fontCellData = FontFactory.GetFont("Helvetica", 8F, Font.NORMAL);
            Font fontCellDataBold = FontFactory.GetFont("Helvetica", 8F, Font.BOLD);
            try {

                document.SetMargins(15, 15, 10, 10);
                PdfWriter writer = PdfWriter.GetInstance(document, outputStream);
                PreCabecera cabecera = new PreCabecera() { FECHA= data[0].FEC_TRANS, HORA = data[0].HOR_TRANS };

                HeaderNAPageEventV6 pageEvent = new HeaderNAPageEventV6(cabecera);
                writer.PageEvent = pageEvent;
                document.Open();
                /*****************************************************************/
                float[] columnWidthsCabecera = { 0.2F,0.3F,0.2F,0.3F };
                PdfPTable tableCabecera = new PdfPTable(columnWidthsCabecera);
                tableCabecera.WidthPercentage = 100f;
                tableCabecera.DefaultCell.UseAscender = true;
                tableCabecera.DefaultCell.UseDescender = true;

                addCellText("RESUMEN DE PAGOS AL FSC\n", font_titulo, tableCabecera, Element.ALIGN_CENTER, Element.ALIGN_CENTER, 4);
                addCellText(" ", font_titulo, tableCabecera, Element.ALIGN_CENTER, Element.ALIGN_CENTER, 4);

                addCellText("Código Modular",font_texto_bold,tableCabecera,Element.ALIGN_CENTER, Element.ALIGN_LEFT);
                addCellText(": " + data[0].ASOCODMOD, font_texto, tableCabecera, Element.ALIGN_CENTER, Element.ALIGN_LEFT);
                addCellText("Tipo/asociado", font_texto_bold, tableCabecera, Element.ALIGN_CENTER, Element.ALIGN_LEFT);
                addCellText(": " + data[0].ASOTIPID, font_texto, tableCabecera, Element.ALIGN_CENTER, Element.ALIGN_LEFT);

                addCellText("Apellidos y nombre(s)", font_texto_bold, tableCabecera, Element.ALIGN_CENTER, Element.ALIGN_LEFT);
                addCellText(": " + data[0].ASOAPENOMDNI, font_texto, tableCabecera, Element.ALIGN_CENTER, Element.ALIGN_LEFT);
                addCellText("Ugel", font_texto_bold, tableCabecera, Element.ALIGN_CENTER, Element.ALIGN_LEFT);
                addCellText(": " + data[0].USEID, font_texto, tableCabecera, Element.ALIGN_CENTER, Element.ALIGN_LEFT);

                document.Add(tableCabecera);

                // tabla  de datos
                float[] columnWidthsDatos = {0.1f,0.15f,0.22f,0.08f,0.1f,0.1f,0.1f,0.15f };
                PdfPTable tableDatos = new PdfPTable(columnWidthsDatos);
                tableDatos.WidthPercentage = 100f;
                tableDatos.SpacingBefore = 10;
                tableDatos.DefaultCell.UseAscender = true;
                tableDatos.DefaultCell.UseDescender = true;
                CustomBorder fullSolidBorder = new CustomBorder(solid, solid, solid, solid);

                addCellText("Número de Deuda", fontCellHeader, tableDatos, Element.ALIGN_CENTER, Element.ALIGN_LEFT, fullSolidBorder);
                addCellText("Número de Acta", fontCellHeader, tableDatos, Element.ALIGN_CENTER, Element.ALIGN_LEFT, fullSolidBorder);
                addCellText("Forma de Pago", fontCellHeader, tableDatos, Element.ALIGN_CENTER, Element.ALIGN_LEFT, fullSolidBorder);
                addCellText("Fecha de Aplicación", fontCellHeader, tableDatos, Element.ALIGN_CENTER, Element.ALIGN_LEFT, fullSolidBorder);
                addCellText("Monto Aplicado", fontCellHeader, tableDatos, Element.ALIGN_CENTER, Element.ALIGN_LEFT, fullSolidBorder);
                addCellText("Monto Devuelto", fontCellHeader, tableDatos, Element.ALIGN_CENTER, Element.ALIGN_LEFT, fullSolidBorder);
                addCellText("Saldo Pendiente", fontCellHeader, tableDatos, Element.ALIGN_CENTER, Element.ALIGN_LEFT, fullSolidBorder);
                addCellText("Estado", fontCellHeader, tableDatos, Element.ALIGN_CENTER, Element.ALIGN_LEFT, fullSolidBorder);

                double totalAplicado = 0;
                double totalCobrado = 0;
                double totalSaldo = 0;
                for (int i = 0; i < data.Count; i++) {
                    addCellText(data[i].NUM_DEU, fontCellData, tableDatos, Element.ALIGN_CENTER, Element.ALIGN_CENTER);
                    addCellText(data[i].NRO_REF_FSC, fontCellData, tableDatos, Element.ALIGN_CENTER, Element.ALIGN_CENTER);
                    addCellText(data[i].FORPAGODES, fontCellData, tableDatos, Element.ALIGN_CENTER, Element.ALIGN_LEFT);
                    addCellText(data[i].FEC_APL_FSC, fontCellData, tableDatos, Element.ALIGN_CENTER, Element.ALIGN_CENTER);
                    addCellText(string.Format("{0:#,##0.00}", data[i].IMP_APL_FSC), fontCellData, tableDatos, Element.ALIGN_CENTER, Element.ALIGN_RIGHT);
                    addCellText(string.Format("{0:#,##0.00}", data[i].IMP_COB_FSC), fontCellData, tableDatos, Element.ALIGN_CENTER, Element.ALIGN_RIGHT);
                    addCellText(string.Format("{0:#,##0.00}", data[i].IMP_SAL_FSC), fontCellData, tableDatos, Element.ALIGN_CENTER, Element.ALIGN_RIGHT);
                    addCellText(data[i].ESTDES, fontCellData, tableDatos, Element.ALIGN_CENTER, Element.ALIGN_LEFT);
                    totalAplicado += data[i].IMP_APL_FSC ?? 0;
                    totalCobrado += data[i].IMP_COB_FSC ?? 0;
                    totalSaldo += data[i].IMP_SAL_FSC ?? 0;
                }

                document.Add(tableDatos);

                // tabla  de totales
                float[] columnWidthsTotales = { 0.4f,0.15f,0.1f,0.1f,0.1f,0.03f,0.12f};
                PdfPTable tableTotales = new PdfPTable(columnWidthsTotales);
                tableTotales.WidthPercentage = 100f;
                tableTotales.SpacingBefore = 10;
                tableTotales.DefaultCell.UseAscender = true;
                tableTotales.DefaultCell.UseDescender = true;

                addCellText(" ", fontCellDataBold, tableTotales, Element.ALIGN_CENTER, Element.ALIGN_RIGHT);
                addCellText("TOTALES S/", fontCellDataBold, tableTotales, Element.ALIGN_CENTER, Element.ALIGN_RIGHT, new CustomBorder(solid,null,solid,solid));
                addCellText(string.Format("{0:#,##0.00}", totalAplicado), fontCellDataBold, tableTotales, Element.ALIGN_CENTER, Element.ALIGN_RIGHT, new CustomBorder(null, null, solid, solid));
                addCellText(string.Format("{0:#,##0.00}", totalCobrado), fontCellDataBold, tableTotales, Element.ALIGN_CENTER, Element.ALIGN_RIGHT, new CustomBorder(null, null, solid, solid));
                addCellText(string.Format("{0:#,##0.00}", totalSaldo), fontCellDataBold, tableTotales, Element.ALIGN_CENTER, Element.ALIGN_RIGHT, new CustomBorder(null, null, solid, solid));
                addCellText(" ", fontCellDataBold, tableTotales, Element.ALIGN_CENTER, Element.ALIGN_RIGHT, new CustomBorder(null, solid, solid, solid));
                addCellText(" ", fontCellDataBold, tableTotales, Element.ALIGN_CENTER, Element.ALIGN_RIGHT);
                document.Add(tableTotales);
                /******************************************************************/

                Paragraph paragraph = new Paragraph("Impreso por : " + data[0].USUNOM, font_texto_bold);
                document.Add(paragraph);

                document.Close();
            }
            catch (Exception ex)
            {

            }

            return outputStream;
        }
    }
}