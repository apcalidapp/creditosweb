using iTextSharp.text;
using iTextSharp.text.pdf;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class DocumentoPreDetalleFSC : DocumentoGenericoV2
    {
        public MemoryStream crear(DetalleReporteFsc data)
        {
            MemoryStream outputStream = new MemoryStream();
            Document document = new Document(PageSize.A4.Rotate());

            Font fontCellHeader = FontFactory.GetFont("Helvetica", 8F, Font.BOLD);
            Font fontCellData = FontFactory.GetFont("Helvetica", 8F, Font.NORMAL);
            Font fontCellDataBold = FontFactory.GetFont("Helvetica", 8F, Font.BOLD);
            Font fontCellDataUnderline = FontFactory.GetFont("Helvetica", 9F, Font.UNDERLINE | Font.BOLD);
            try
            {
                Cabecera cab = data.CABECERA[0];
                document.SetMargins(15, 15, 10, 10);
                PdfWriter writer = PdfWriter.GetInstance(document, outputStream);
                PreCabecera cabeceraHoja = new PreCabecera() { FECHA = cab.FEC_TRANS, HORA = cab.HOR_TRANS };

                HeaderNAPageEventV6 pageEvent = new HeaderNAPageEventV6(cabeceraHoja, true);
                writer.PageEvent = pageEvent;
                document.Open();
                /*****************************************************************/
                float[] columnWidthsCabecera = { 0.1f,0.1f,0.15f,0.35f,0.05f,0.25f };
                PdfPTable tableCabecera = new PdfPTable(columnWidthsCabecera);
                tableCabecera.WidthPercentage = 100f;
                tableCabecera.DefaultCell.UseAscender = true;
                tableCabecera.DefaultCell.UseDescender = true;

                addCellText("DETALLE DE PAGOS AL FSC\n", font_titulo, tableCabecera,
                    new PdfPCellConfig {
                        VerticalAlignment= Element.ALIGN_CENTER,
                        HorizontalAlignment= Element.ALIGN_CENTER,
                        Colspan= columnWidthsCabecera.Length
                    });

                addCellText(" ", font_titulo, tableCabecera,
                    new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_CENTER,
                        HorizontalAlignment = Element.ALIGN_CENTER,
                        Colspan = columnWidthsCabecera.Length
                    });

                addCellText("Código Modular", font_texto_bold, tableCabecera, 
                    new PdfPCellConfig { 
                        VerticalAlignment = Element.ALIGN_CENTER,
                        HorizontalAlignment= Element.ALIGN_LEFT
                    });


                addCellText(": " + cab.ASOCODMOD, font_texto, tableCabecera, new PdfPCellConfig
                {
                    VerticalAlignment = Element.ALIGN_CENTER,
                    HorizontalAlignment = Element.ALIGN_LEFT
                });
                addCellText("Señor(a)", font_texto_bold, tableCabecera, new PdfPCellConfig { VerticalAlignment = Element.ALIGN_CENTER, HorizontalAlignment = Element.ALIGN_LEFT, PaddingTop=2,PaddingBottom=2 });
                addCellText(": " + cab.ASOAPENOMDNI, font_texto, tableCabecera, new PdfPCellConfig { VerticalAlignment = Element.ALIGN_CENTER, HorizontalAlignment = Element.ALIGN_LEFT, PaddingTop = 2, PaddingBottom = 2 });
                addCellText("Ugel", font_texto_bold, tableCabecera, new PdfPCellConfig { VerticalAlignment = Element.ALIGN_CENTER, HorizontalAlignment = Element.ALIGN_LEFT, PaddingTop = 2, PaddingBottom = 2 });
                addCellText(": " + cab.USEID, font_texto, tableCabecera, new PdfPCellConfig { VerticalAlignment = Element.ALIGN_CENTER, HorizontalAlignment = Element.ALIGN_LEFT, PaddingTop = 2, PaddingBottom = 2 });

                addCellText("N° Deuda", font_texto_bold, tableCabecera, new PdfPCellConfig { VerticalAlignment = Element.ALIGN_CENTER, HorizontalAlignment = Element.ALIGN_LEFT, PaddingTop = 2, PaddingBottom = 2 });
                addCellText(": " + cab.NUM_DEU, font_texto, tableCabecera, new PdfPCellConfig { VerticalAlignment = Element.ALIGN_CENTER, HorizontalAlignment = Element.ALIGN_LEFT, PaddingTop = 2, PaddingBottom = 2 });
                addCellText("Tipo de Deuda", font_texto_bold, tableCabecera, new PdfPCellConfig { VerticalAlignment = Element.ALIGN_CENTER, HorizontalAlignment = Element.ALIGN_LEFT, PaddingTop = 2, PaddingBottom = 2 });
                addCellText(": " + cab.FORPAGODES, font_texto, tableCabecera, new PdfPCellConfig { VerticalAlignment = Element.ALIGN_CENTER, HorizontalAlignment = Element.ALIGN_LEFT, PaddingTop = 2, PaddingBottom = 2 });
                addCellText(" ", font_texto_bold, tableCabecera, new PdfPCellConfig { VerticalAlignment = Element.ALIGN_CENTER, HorizontalAlignment = Element.ALIGN_LEFT, PaddingTop = 2, PaddingBottom = 2 });
                addCellText(" ", font_texto, tableCabecera, new PdfPCellConfig { VerticalAlignment = Element.ALIGN_CENTER, HorizontalAlignment = Element.ALIGN_LEFT, PaddingTop = 2, PaddingBottom = 2 });

                addCellText("Fecha", font_texto_bold, tableCabecera, new PdfPCellConfig { VerticalAlignment = Element.ALIGN_CENTER, HorizontalAlignment = Element.ALIGN_LEFT, PaddingTop = 2, PaddingBottom = 2 });
                addCellText(": " + cab.FEC_APL_FSC, font_texto, tableCabecera, new PdfPCellConfig { VerticalAlignment = Element.ALIGN_CENTER, HorizontalAlignment = Element.ALIGN_LEFT, PaddingTop = 2, PaddingBottom = 2 });
                addCellText("Lugar de Generación", font_texto_bold, tableCabecera, new PdfPCellConfig { VerticalAlignment = Element.ALIGN_CENTER, HorizontalAlignment = Element.ALIGN_LEFT, PaddingTop = 2, PaddingBottom = 2 });
                addCellText(": " + cab.OFDESNOM, font_texto, tableCabecera, new PdfPCellConfig { VerticalAlignment = Element.ALIGN_CENTER, HorizontalAlignment = Element.ALIGN_LEFT, PaddingTop = 2, PaddingBottom = 2 });
                addCellText(" ", font_texto_bold, tableCabecera, new PdfPCellConfig { VerticalAlignment = Element.ALIGN_CENTER, HorizontalAlignment = Element.ALIGN_LEFT, PaddingTop = 2, PaddingBottom = 2 });
                addCellText(" ", font_texto, tableCabecera, new PdfPCellConfig { VerticalAlignment = Element.ALIGN_CENTER, HorizontalAlignment = Element.ALIGN_LEFT, PaddingTop = 2, PaddingBottom = 2 });

                document.Add(tableCabecera);

                // tabla de datos
                float[] columnWidthsDatos = { 
                    0.04f, //corr pag
                    0.04f, //tipo
                    0.04f, //pago
                    0.1f, //N° Docum
                    0.08f, //F. Operación
                    0.1f, //Reg.Sis
                    0.08f, // Año/Mes
                    0.08f, //Cobrado
                    0.06f, //Dev
                    0.06f, //Apli
                    0.06f, //Cred
                    0.06f, //Cuo
                    0.04f, //Banco
                    0.1f, //Cuenta
                    0.07f, //Usuario
                };
                
                PdfPTable tableDatos = new PdfPTable(columnWidthsDatos);
                tableDatos.WidthPercentage = 100f;
                tableDatos.SpacingBefore = 10;
                tableDatos.DefaultCell.UseAscender = true;
                tableDatos.DefaultCell.UseDescender = true;

                CustomBorder fullBorder = new CustomBorder(solid, solid, solid, solid);
                addCellText("Corr Pag", fontCellHeader, tableDatos, 
                    new PdfPCellConfig { 
                        VerticalAlignment = Element.ALIGN_CENTER,
                        HorizontalAlignment = Element.ALIGN_CENTER,
                        CustomBorder = fullBorder,
                        Rowspan = 2,
                        PaddingBottom = 2,PaddingTop = 2,
                    });
                addCellText("Del Pag", fontCellHeader, tableDatos, 
                    new PdfPCellConfig { 
                        VerticalAlignment= Element.ALIGN_CENTER,
                        HorizontalAlignment= Element.ALIGN_CENTER,
                        CustomBorder = fullBorder,
                        Colspan=6,
                        PaddingBottom = 2,
                        PaddingTop = 2,
                    });
                addCellText("Importe", fontCellHeader, tableDatos,
                    new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_CENTER,
                        HorizontalAlignment = Element.ALIGN_CENTER,
                        CustomBorder = fullBorder,
                        Colspan = 3,
                        PaddingBottom = 2,
                        PaddingTop = 2,
                    });
                addCellText("Destino", fontCellHeader, tableDatos,
                    new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_CENTER,
                        HorizontalAlignment = Element.ALIGN_CENTER,
                        CustomBorder = fullBorder,
                        Colspan = 2,
                        PaddingBottom = 2,
                        PaddingTop = 2,
                    });
                addCellText("Banco", fontCellHeader, tableDatos,
                    new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_CENTER,
                        HorizontalAlignment = Element.ALIGN_CENTER,
                        CustomBorder = fullBorder,
                        Rowspan = 2,
                        PaddingBottom = 2,
                        PaddingTop = 2,
                    });
                addCellText("Cuenta", fontCellHeader, tableDatos,
                    new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_CENTER,
                        HorizontalAlignment = Element.ALIGN_CENTER,
                        CustomBorder = fullBorder,
                        Rowspan = 2,
                        PaddingBottom = 2,
                        PaddingTop = 2,
                    });
                addCellText("Usuario", fontCellHeader, tableDatos,
                    new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_CENTER,
                        HorizontalAlignment = Element.ALIGN_CENTER,
                        CustomBorder = fullBorder,
                        Rowspan = 2,
                        PaddingBottom = 2,
                        PaddingTop = 2,
                    });


                addCellText("Tipo", fontCellHeader, tableDatos,
                    new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_CENTER,
                        HorizontalAlignment = Element.ALIGN_CENTER,
                        CustomBorder = new CustomBorder(null, null, null, solid),
                        PaddingBottom = 2,
                        PaddingTop = 2,
                    });
                addCellText("Pago", fontCellHeader, tableDatos,
                    new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_CENTER,
                        HorizontalAlignment = Element.ALIGN_CENTER,
                        CustomBorder = new CustomBorder(null, null, null, solid),
                        PaddingBottom = 2,
                        PaddingTop = 2,
                    });
                addCellText("N°Docum.", fontCellHeader, tableDatos,
                    new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_CENTER,
                        HorizontalAlignment = Element.ALIGN_CENTER,
                        CustomBorder = new CustomBorder(null, null, null, solid),
                        PaddingBottom = 2,
                        PaddingTop = 2,
                    });
                addCellText("F.Operación", fontCellHeader, tableDatos,
                    new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_CENTER,
                        HorizontalAlignment = Element.ALIGN_CENTER,
                        CustomBorder = new CustomBorder(null, null, null, solid),
                        PaddingBottom = 2,
                        PaddingTop = 2,
                    });
                addCellText("Reg.Sis", fontCellHeader, tableDatos, new PdfPCellConfig
                {
                    VerticalAlignment = Element.ALIGN_CENTER,
                    HorizontalAlignment = Element.ALIGN_CENTER,
                    CustomBorder = new CustomBorder(null, null, null, solid),
                    PaddingBottom = 2,
                    PaddingTop = 2,
                });
                addCellText("Año/Mes", fontCellHeader, tableDatos, new PdfPCellConfig
                {
                    VerticalAlignment = Element.ALIGN_CENTER,
                    HorizontalAlignment = Element.ALIGN_CENTER,
                    CustomBorder = new CustomBorder(null, null, null, solid),
                    PaddingBottom = 2,
                    PaddingTop = 2,
                });
                addCellText("Cobrado", fontCellHeader, tableDatos, new PdfPCellConfig
                {
                    VerticalAlignment = Element.ALIGN_CENTER,
                    HorizontalAlignment = Element.ALIGN_CENTER,
                    CustomBorder = new CustomBorder(solid, null, null, solid),
                    PaddingBottom = 2,
                    PaddingTop = 2,
                });
                addCellText("Dev.", fontCellHeader, tableDatos, new PdfPCellConfig
                {
                    VerticalAlignment = Element.ALIGN_CENTER,
                    HorizontalAlignment = Element.ALIGN_CENTER,
                    CustomBorder = new CustomBorder(null, null, null, solid),
                    PaddingBottom = 2,
                    PaddingTop = 2,
                });
                addCellText("Aplic.", fontCellHeader, tableDatos, new PdfPCellConfig
                {
                    VerticalAlignment = Element.ALIGN_CENTER,
                    HorizontalAlignment = Element.ALIGN_CENTER,
                    CustomBorder = new CustomBorder(null, null, null, solid),
                    PaddingBottom = 2,
                    PaddingTop = 2,
                });
                addCellText("Cred.", fontCellHeader, tableDatos, new PdfPCellConfig
                {
                    VerticalAlignment = Element.ALIGN_CENTER,
                    HorizontalAlignment = Element.ALIGN_CENTER,
                    CustomBorder = new CustomBorder(solid, null, null, solid),
                    PaddingBottom = 2,
                    PaddingTop = 2,
                });
                addCellText("Cuo.", fontCellHeader, tableDatos, new PdfPCellConfig
                {
                    VerticalAlignment = Element.ALIGN_CENTER,
                    HorizontalAlignment = Element.ALIGN_CENTER,
                    CustomBorder = new CustomBorder(null, null, null, solid),
                    PaddingBottom = 2,
                    PaddingTop = 2,
                });

                double totalCobrado = 0;
                double totalDevolucion = 0;
                double totalAplicado = 0;
                if (data.DETALLE != null)
                {
                    for (int i = 0; i < data.DETALLE.Count; i++)
                    {

                        addCellText(data.DETALLE[i].COR_COB_DEU, fontCellData, tableDatos, new PdfPCellConfig
                        {
                            VerticalAlignment = Element.ALIGN_CENTER,
                            HorizontalAlignment = Element.ALIGN_CENTER,
                            PaddingBottom = 2,
                            PaddingTop = 2,
                        });
                        addCellText(data.DETALLE[i].TIP_MOV_DEU, fontCellData, tableDatos, new PdfPCellConfig { VerticalAlignment = Element.ALIGN_CENTER, HorizontalAlignment = Element.ALIGN_CENTER, PaddingBottom = 2, PaddingTop = 2 });
                        addCellText(data.DETALLE[i].FORPAGABR, fontCellData, tableDatos, new PdfPCellConfig { VerticalAlignment = Element.ALIGN_CENTER, HorizontalAlignment = Element.ALIGN_CENTER, PaddingBottom = 2, PaddingTop = 2 });
                        addCellText(data.DETALLE[i].NROOPE, fontCellData, tableDatos, new PdfPCellConfig { VerticalAlignment = Element.ALIGN_CENTER, HorizontalAlignment = Element.ALIGN_CENTER, PaddingBottom = 2, PaddingTop = 2 });
                        addCellText(data.DETALLE[i].FOPERAC, fontCellData, tableDatos, new PdfPCellConfig { VerticalAlignment = Element.ALIGN_CENTER, HorizontalAlignment = Element.ALIGN_CENTER, PaddingBottom = 2, PaddingTop = 2 });
                        addCellText(data.DETALLE[i].FEC_CRE_COB_FSC, fontCellData, tableDatos, new PdfPCellConfig { VerticalAlignment = Element.ALIGN_CENTER, HorizontalAlignment = Element.ALIGN_CENTER, PaddingBottom = 2, PaddingTop = 2 });
                        addCellText(data.DETALLE[i].ANO_COB + "/" + data.DETALLE[i].MES_COB, fontCellData, tableDatos, new PdfPCellConfig
                        {
                            VerticalAlignment = Element.ALIGN_CENTER,
                            HorizontalAlignment = Element.ALIGN_CENTER,
                            PaddingBottom = 2,
                            PaddingTop = 2,
                        });
                        addCellText(string.Format("{0:#,##0.00}", data.DETALLE[i].COBRADO), fontCellData, tableDatos, new PdfPCellConfig
                        {
                            VerticalAlignment = Element.ALIGN_CENTER,
                            HorizontalAlignment = Element.ALIGN_RIGHT,
                            PaddingBottom = 2,
                            PaddingTop = 2,
                        });
                        addCellText(string.Format("{0:#,##0.00}", data.DETALLE[i].DEVOLUCION), fontCellData, tableDatos, new PdfPCellConfig
                        {
                            VerticalAlignment = Element.ALIGN_CENTER,
                            HorizontalAlignment = Element.ALIGN_RIGHT,
                            PaddingBottom = 2,
                            PaddingTop = 2,
                        });
                        addCellText(string.Format("{0:#,##0.00}", data.DETALLE[i].APLICACION), fontCellData, tableDatos, new PdfPCellConfig
                        {
                            VerticalAlignment = Element.ALIGN_CENTER,
                            HorizontalAlignment = Element.ALIGN_RIGHT,
                            PaddingBottom = 2,
                            PaddingTop = 2,
                        });
                        addCellText(" ", fontCellData, tableDatos, new PdfPCellConfig { });
                        addCellText(" ", fontCellData, tableDatos, new PdfPCellConfig { });
                        addCellText(data.DETALLE[i].BANCOID, fontCellData, tableDatos, new PdfPCellConfig
                        {
                            VerticalAlignment = Element.ALIGN_CENTER,
                            HorizontalAlignment = Element.ALIGN_CENTER,
                            PaddingBottom = 2,
                            PaddingTop = 2,
                        });
                        addCellText(data.DETALLE[i].CCBCOID, fontCellData, tableDatos, new PdfPCellConfig
                        {
                            VerticalAlignment = Element.ALIGN_CENTER,
                            HorizontalAlignment = Element.ALIGN_CENTER,
                            PaddingBottom = 2,
                            PaddingTop = 2,
                        });
                        addCellText(data.DETALLE[i].USU_COB_DEU, fontCellData, tableDatos, new PdfPCellConfig
                        {
                            VerticalAlignment = Element.ALIGN_CENTER,
                            HorizontalAlignment = Element.ALIGN_CENTER,
                            PaddingBottom = 2,
                            PaddingTop = 2,
                        });
                        totalCobrado += data.DETALLE[i].COBRADO ?? 0;
                        totalDevolucion += data.DETALLE[i].DEVOLUCION ?? 0;
                        totalAplicado += data.DETALLE[i].APLICACION ?? 0;

                    }
                }

                document.Add(tableDatos);

                // tabla de totales
                float[] columnWidthsTotales = {
                    0.04f, //corr pag
                    0.04f, //tipo
                    0.04f, //pago
                    0.08f, //N° Docum
                    0.1f, //F. Operación
                    0.1f, //Reg.Sis
                    0.08f, // Año/Mes
                    0.08f, //Cobrado
                    0.06f, //Dev
                    0.06f, //Apli
                    0.06f, //Cred
                    0.06f, //Cuo
                    0.04f, //Banco
                    0.1f, //Cuenta
                    0.07f, //Usuario
                };

                PdfPTable tableTotales = new PdfPTable(columnWidthsTotales);
                tableTotales.WidthPercentage = 100f;
                tableTotales.SpacingBefore = 10;
                tableTotales.DefaultCell.UseAscender = true;
                tableTotales.DefaultCell.UseDescender = true;

                
                addCellText("", fontCellDataBold, tableTotales,
                    new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_CENTER,
                        HorizontalAlignment = Element.ALIGN_CENTER,
                        CustomBorder = new CustomBorder(null, null, null, null),
                        Colspan = 6
                    });

                addCellText("TOTALES", fontCellDataBold, tableTotales,
                    new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_CENTER,
                        HorizontalAlignment = Element.ALIGN_CENTER,
                        CustomBorder = new CustomBorder(solid, null, solid, solid),
                        PaddingBottom = 4,
                        PaddingTop=4
                    });

                addCellText(string.Format("{0:#,##0.00}", totalCobrado), fontCellDataBold, tableTotales, 
                    new PdfPCellConfig { 
                        VerticalAlignment= Element.ALIGN_CENTER,
                        HorizontalAlignment = Element.ALIGN_RIGHT,
                        CustomBorder = new CustomBorder(null, null, solid, solid),
                        PaddingBottom = 4,
                        PaddingTop = 4
                    });
                addCellText(string.Format("{0:#,##0.00}", totalDevolucion), fontCellDataBold, tableTotales,
                    new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_CENTER,
                        HorizontalAlignment = Element.ALIGN_RIGHT,
                        CustomBorder = new CustomBorder(null, null, solid, solid),
                        PaddingBottom = 4,
                        PaddingTop = 4
                    });
                addCellText(string.Format("{0:#,##0.00}", totalAplicado), fontCellDataBold, tableTotales,
                    new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_CENTER,
                        HorizontalAlignment = Element.ALIGN_RIGHT,
                        CustomBorder = new CustomBorder(null, solid, solid, solid),
                        PaddingBottom = 4,
                        PaddingTop = 4,
                        PaddingRight = 2
                    });
                addCellText(" ", fontCellDataBold, tableTotales,
                    new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_CENTER,
                        HorizontalAlignment = Element.ALIGN_CENTER,
                        CustomBorder = new CustomBorder(null, null, null, null),
                        Padding = 2,
                        Colspan = 5
                    });
                
                document.Add(tableTotales);

                /********************* RESUMEN *************************************/
                // tabla resumen
                float[] columnWidthsResumen = { 0.8f, 0.2f };
                PdfPTable tableResumen = new PdfPTable(columnWidthsResumen);
                tableResumen.WidthPercentage = 100f;
                
                tableResumen.DefaultCell.UseAscender = true;
                tableResumen.DefaultCell.UseDescender = true;


                addCellText("Deuda al Fondo Solidario:", font_texto, tableResumen, new PdfPCellConfig
                {
                    VerticalAlignment = Element.ALIGN_CENTER,
                    HorizontalAlignment = Element.ALIGN_RIGHT
                });
                addCellText(string.Format("{0:#,##0.00}", cab.DEUFONSOL), font_texto, tableResumen, new PdfPCellConfig
                {
                    VerticalAlignment = Element.ALIGN_CENTER,
                    HorizontalAlignment = Element.ALIGN_RIGHT
                });
                addCellText("Devolución al Fondo Solidario:", font_texto, tableResumen, new PdfPCellConfig
                {
                    VerticalAlignment = Element.ALIGN_CENTER,
                    HorizontalAlignment = Element.ALIGN_RIGHT,
                    PaddingTop = 4,
                    PaddingBottom = 2
                });
                addCellText(string.Format("{0:#,##0.00}", cab.DEVFONSOL), font_texto, tableResumen, new PdfPCellConfig
                {
                    VerticalAlignment = Element.ALIGN_CENTER,
                    HorizontalAlignment = Element.ALIGN_RIGHT,
                    PaddingTop = 4,
                    PaddingBottom = 2
                });
                addCellText("Saldo Pendiente:", font_texto, tableResumen, new PdfPCellConfig
                {
                    VerticalAlignment = Element.ALIGN_CENTER,
                    HorizontalAlignment = Element.ALIGN_RIGHT,
                    PaddingTop = 4
                });
                addCellText(string.Format("{0:#,##0.00}", cab.SALFONSOL), font_texto, tableResumen, new PdfPCellConfig
                {
                    VerticalAlignment = Element.ALIGN_CENTER,
                    HorizontalAlignment = Element.ALIGN_RIGHT,
                    CustomBorder = new CustomBorder(null, null, solid, null),
                    PaddingTop = 4
                });
                addCellText(" ", font_texto, tableResumen, new PdfPCellConfig
                {
                    VerticalAlignment = Element.ALIGN_CENTER,
                    HorizontalAlignment = Element.ALIGN_RIGHT,
                    Colspan = 2
                });
                addCellText("Importe Devuelto al FSC en Exceso:", font_texto, tableResumen, new PdfPCellConfig
                {
                    VerticalAlignment = Element.ALIGN_CENTER,
                    HorizontalAlignment = Element.ALIGN_RIGHT,
                    PaddingTop = 4
                });
                addCellText(string.Format("{0:#,##0.00}", cab.IMPDEVFSCEXC), font_texto, tableResumen, new PdfPCellConfig
                {
                    VerticalAlignment = Element.ALIGN_CENTER,
                    HorizontalAlignment = Element.ALIGN_RIGHT,
                    PaddingTop = 4
                });
                addCellText("Exceso Devuelto al Asociado:", font_texto, tableResumen, new PdfPCellConfig
                {
                    VerticalAlignment = Element.ALIGN_CENTER,
                    HorizontalAlignment = Element.ALIGN_RIGHT,
                    PaddingTop = 4,
                    PaddingBottom = 2
                });
                addCellText(string.Format("{0:#,##0.00}", cab.EXCDEV), font_texto, tableResumen, new PdfPCellConfig
                {
                    VerticalAlignment = Element.ALIGN_CENTER,
                    HorizontalAlignment = Element.ALIGN_RIGHT,
                    PaddingTop = 4,
                    PaddingBottom = 2
                });
                addCellText("Exceso por Devolver:", font_texto, tableResumen, new PdfPCellConfig
                {
                    VerticalAlignment = Element.ALIGN_CENTER,
                    HorizontalAlignment = Element.ALIGN_RIGHT,
                    PaddingTop = 4
                });
                addCellText(string.Format("{0:#,##0.00}", cab.EXCXDEV), font_texto, tableResumen, new PdfPCellConfig
                {
                    VerticalAlignment = Element.ALIGN_CENTER,
                    HorizontalAlignment = Element.ALIGN_RIGHT,
                    CustomBorder = new CustomBorder(null, null, solid, null),
                    PaddingTop = 4
                });

                // tabla de pie
                float[] columnWidthsTabla = { 0.4f, 0.6f };
                PdfPTable tablePiePagina = new PdfPTable(columnWidthsTabla);
                tablePiePagina.WidthPercentage = 100f;
                tablePiePagina.SpacingBefore = 10;
                tablePiePagina.DefaultCell.UseAscender = true;
                tablePiePagina.DefaultCell.UseDescender = true;

                addCellText(" ", font_texto, tablePiePagina,
                    new PdfPCellConfig
                    {
                        CustomBorder = new CustomBorder(null, null, solid, null),
                        Colspan = 2
                    });
                addCellText("Resumen de Deuda al FSC", fontCellDataUnderline, tablePiePagina,
                    new PdfPCellConfig
                    {
                        Colspan = 2
                    });
                addCellText(" ", font_texto, tablePiePagina,
                     new PdfPCellConfig
                     {
                         CustomBorder = new CustomBorder(null, null, null, null),
                         Colspan = 2
                     });
                addCellTable(tableResumen, tablePiePagina, new PdfPCellConfig
                {
                    CustomBorder = new CustomBorder(solid, solid, solid, solid),
                    PaddingLeft = 8,
                    PaddingRight = 8,
                    PaddingTop = 8,
                    PaddingBottom = 8,
                });
                addCellText("", fontCellData, tablePiePagina, new PdfPCellConfig { });
                document.Add(tablePiePagina);
                /******************************************************************/

                Paragraph paragraph = new Paragraph("Impreso por : " + cab.USUNOM, font_texto_bold);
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