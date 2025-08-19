using iTextSharp.text.pdf;
using iTextSharp.text;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web;
using iTextSharp.text.pdf.draw;
using System.Security.Cryptography;
using iTextSharp.tool.xml.html;

namespace DocumentosDigitales.Models
{
    public class DocumentoResumenCtaInd : DocumentoGenericoV2
    {
        public MemoryStream crear(CuentaIndividualData data)
        {
            MemoryStream outputStream = new MemoryStream();
            Document document = new Document(PageSize.A4);

            font_titulo = FontFactory.GetFont("Helvetica", 11F, Font.BOLD);
            font_texto = FontFactory.GetFont("Helvetica", 8F, Font.NORMAL);
            font_texto_bold = FontFactory.GetFont("Helvetica", 8F, Font.BOLD);
            font_texto_bold_cursiva_7 = FontFactory.GetFont("Helvetica", 8F, Font.BOLD | Font.ITALIC);
            font_texto_cursiva_7 = FontFactory.GetFont("Helvetica", 8F, Font.NORMAL | Font.ITALIC);

            Font fontCellHeader = FontFactory.GetFont("Helvetica", 8F, Font.BOLD);
            Font fontCellData = FontFactory.GetFont("Helvetica", 8F, Font.NORMAL);
            Font fontCellDataBold = FontFactory.GetFont("Helvetica", 8F, Font.BOLD);
            Font fontCellDataUnderline = FontFactory.GetFont("Helvetica", 9F, Font.UNDERLINE | Font.BOLD);
            LineSeparator linea = new LineSeparator(1f, 100f, BaseColor.BLACK, 1, 1);
            
            try
            {
                
                document.SetMargins(15, 15, 15, 10);
                PdfWriter writer = PdfWriter.GetInstance(document, outputStream);
                PreCabecera cabeceraHoja = new PreCabecera() { FECHA = data.RESULTADO[0].FECHA, HORA = data.RESULTADO[0].HORA };

                HeaderNAPageEventV7 pageEvent = new HeaderNAPageEventV7(cabeceraHoja, data, false);
                writer.PageEvent = pageEvent;
                document.Open();

                if (data.DETALLE_ACUM != null && data.DETALLE_ACUM.Count > 0)
                {
                    PdfPTable tableCabecera = new PdfPTable(new float[] { 0.2f, 0.1f, 0.03f, 0.26f, 0.2f, 0.1f, 0.03f, 0.08f });
                    tableCabecera.WidthPercentage = 100f;
                    tableCabecera.DefaultCell.UseAscender = true;
                    tableCabecera.DefaultCell.UseDescender = true;
                    tableCabecera.SpacingAfter = 15;


                    document.Add(tableCabecera);


                    Paragraph p = new Paragraph("RESUMEN PERIODO ACUMULADO Y CUENTA INDIVIDUAL POR AÑO DE  " +
                            ObjectUtil.NombreMes(data.CABECERA[0].ASOFRESNOM.Substring(3, 2)).Substring(0, 3) + " " +
                            data.CABECERA[0].ASOFRESNOM.Substring(6, 4) + " A DIC " +
                            (Int32.Parse(data.CABECERA[0].ULTANO) - 1), font_titulo);
                    p.SpacingAfter = 5;
                    document.Add(p);

                    /************************************ TABLA RESUMEN ACUMULADO ***************************/

                    PdfPTable tableResAcum = new PdfPTable(new float[] { 0.2f, 0.16f, 0.16f, 0.16f, 0.16f, 0.16f });
                    tableResAcum.WidthPercentage = 100f;
                    tableResAcum.DefaultCell.UseAscender = true;
                    tableResAcum.DefaultCell.UseDescender = true;
                    tableResAcum.SpacingAfter = 5;

                    addCellText("AÑO", font_titulo, tableResAcum, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_LEFT,
                        CustomBorder = new CustomBorder(solid, null, solid, solid),
                        Padding = 4
                    });

                    addCellText("CAPITAL\nINICIAL", font_titulo, tableResAcum, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_LEFT,
                        CustomBorder = new CustomBorder(null, null, solid, solid),
                        Padding = 4
                    });
                    addCellText("INTERÉS\nACUMULADO", font_titulo, tableResAcum, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_LEFT,
                        CustomBorder = new CustomBorder(null, null, solid, solid),
                        Padding = 4
                    });
                    addCellText("BONUS\nACUMULADO", font_titulo, tableResAcum, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_LEFT,
                        CustomBorder = new CustomBorder(null, null, solid, solid),
                        Padding = 4
                    });
                    addCellText("APORTE\nACUMULADO", font_titulo, tableResAcum, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_LEFT,
                        CustomBorder = new CustomBorder(null, null, solid, solid),
                        Padding = 4
                    });
                    addCellText("TOTAL\nACUMULADO", font_titulo, tableResAcum, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_LEFT,
                        CustomBorder = new CustomBorder(null, solid, solid, solid),
                        Padding = 4
                    });

                    addCellText(ObjectUtil.NombreMes(data.CABECERA[0].ASOFRESNOM.Substring(3, 2)).Substring(0, 3) + " " +
                           data.CABECERA[0].ASOFRESNOM.Substring(6, 4) + " A DIC 1996", font_titulo, tableResAcum, new PdfPCellConfig
                           {
                               VerticalAlignment = Element.ALIGN_TOP,
                               HorizontalAlignment = Element.ALIGN_LEFT,
                               Colspan = 5,
                               Padding = 4
                           });

                    addCellText(string.Format("{0:#,##0.00}", data.DETALLE_ACUM[0].ACUMESANT) + "", font_texto, tableResAcum, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_RIGHT,
                        Padding = 4
                    });


                    foreach (CuentaIndividualData.DetalleAcumulado det in data.DETALLE_ACUM)
                    {
                        addCellText(det.ANO, font_texto, tableResAcum, new PdfPCellConfig
                        {
                            VerticalAlignment = Element.ALIGN_TOP,
                            HorizontalAlignment = Element.ALIGN_LEFT,
                            PaddingTop = 2,
                            PaddingLeft = 4,
                        });
                        addCellText(string.Format("{0:#,##0.00}", det.ACUMESANT), font_texto, tableResAcum, new PdfPCellConfig
                        {
                            VerticalAlignment = Element.ALIGN_TOP,
                            HorizontalAlignment = Element.ALIGN_RIGHT,
                            PaddingTop = 2
                        });
                        addCellText(string.Format("{0:#,##0.00}", det.INTCAPACU), font_texto, tableResAcum, new PdfPCellConfig
                        {
                            VerticalAlignment = Element.ALIGN_TOP,
                            HorizontalAlignment = Element.ALIGN_RIGHT,
                            PaddingTop = 2
                        });
                        addCellText(string.Format("{0:#,##0.00}", det.BONOS), font_texto, tableResAcum, new PdfPCellConfig
                        {
                            VerticalAlignment = Element.ALIGN_TOP,
                            HorizontalAlignment = Element.ALIGN_RIGHT,
                            PaddingTop = 2
                        });
                        addCellText(string.Format("{0:#,##0.00}", det.CAPITAL), font_texto, tableResAcum, new PdfPCellConfig
                        {
                            VerticalAlignment = Element.ALIGN_TOP,
                            HorizontalAlignment = Element.ALIGN_RIGHT,
                            PaddingTop = 2
                        });
                        addCellText(string.Format("{0:#,##0.00}", det.ACUMULADO), font_texto, tableResAcum, new PdfPCellConfig
                        {
                            VerticalAlignment = Element.ALIGN_TOP,
                            HorizontalAlignment = Element.ALIGN_RIGHT,
                            PaddingTop = 2,
                            PaddingRight = 4,
                        });
                    }

                    document.Add(tableResAcum);

                    document.Add(linea);
                }


                if (data.DETALLEXULTANIO!= null && data.DETALLEXULTANIO.Count > 0)
                {
                    PdfPTable tableCabecera = new PdfPTable(new float[] { 0.2f, 0.1f, 0.03f, 0.26f, 0.2f, 0.1f, 0.03f, 0.08f });
                    tableCabecera.WidthPercentage = 100f;
                    tableCabecera.DefaultCell.UseAscender = true;
                    tableCabecera.DefaultCell.UseDescender = true;
                    tableCabecera.SpacingAfter = 15;


                    document.Add(tableCabecera);


                    Paragraph p = new Paragraph("DETALLE DE CUENTA INDIVIDUAL AÑO: " + data.CABECERA[0].ULTANO, font_titulo);
                    p.SpacingAfter = 5;
                    document.Add(p);

                    /************************************ TABLA RESUMEN ACUMULADO ***************************/

                    PdfPTable tableResAcum = new PdfPTable(new float[] { 0.2f, 0.16f, 0.16f, 0.16f, 0.16f, 0.16f });
                    tableResAcum.WidthPercentage = 100f;
                    tableResAcum.DefaultCell.UseAscender = true;
                    tableResAcum.DefaultCell.UseDescender = true;
                    tableResAcum.SpacingAfter = 5;

                    addCellText("AÑO", font_titulo, tableResAcum, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_LEFT,
                        CustomBorder = new CustomBorder(solid, null, solid, solid),
                        Padding = 4
                    });

                    addCellText("CAPITAL\nINICIAL", font_titulo, tableResAcum, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_LEFT,
                        CustomBorder = new CustomBorder(null, null, solid, solid),
                        Padding = 4
                    });
                    addCellText("INTERÉS\nACUMULADO", font_titulo, tableResAcum, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_LEFT,
                        CustomBorder = new CustomBorder(null, null, solid, solid),
                        Padding = 4
                    });
                    addCellText("BONUS\nACUMULADO", font_titulo, tableResAcum, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_LEFT,
                        CustomBorder = new CustomBorder(null, null, solid, solid),
                        Padding = 4
                    });
                    addCellText("APORTE\nACUMULADO", font_titulo, tableResAcum, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_LEFT,
                        CustomBorder = new CustomBorder(null, null, solid, solid),
                        Padding = 4
                    });
                    addCellText("TOTAL\nACUMULADO", font_titulo, tableResAcum, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_LEFT,
                        CustomBorder = new CustomBorder(null, solid, solid, solid),
                        Padding = 4
                    });

                  
                    foreach (CuentaIndividualData.DetalleAcumulado det in data.DETALLEXULTANIO)
                    {
                        addCellText(det.ANO+" "+det.MES, font_texto, tableResAcum, new PdfPCellConfig
                        {
                            VerticalAlignment = Element.ALIGN_TOP,
                            HorizontalAlignment = Element.ALIGN_LEFT,
                            PaddingTop = 2,
                            PaddingLeft = 4,
                        });
                        addCellText(string.Format("{0:#,##0.00}", det.ACUMESANT), font_texto, tableResAcum, new PdfPCellConfig
                        {
                            VerticalAlignment = Element.ALIGN_TOP,
                            HorizontalAlignment = Element.ALIGN_RIGHT,
                            PaddingTop = 2
                        });
                        addCellText(string.Format("{0:#,##0.00}", det.INTCAPACU), font_texto, tableResAcum, new PdfPCellConfig
                        {
                            VerticalAlignment = Element.ALIGN_TOP,
                            HorizontalAlignment = Element.ALIGN_RIGHT,
                            PaddingTop = 2
                        });
                        addCellText(string.Format("{0:#,##0.00}", det.BONOS), font_texto, tableResAcum, new PdfPCellConfig
                        {
                            VerticalAlignment = Element.ALIGN_TOP,
                            HorizontalAlignment = Element.ALIGN_RIGHT,
                            PaddingTop = 2
                        });
                        addCellText(string.Format("{0:#,##0.00}", det.CAPITAL), font_texto, tableResAcum, new PdfPCellConfig
                        {
                            VerticalAlignment = Element.ALIGN_TOP,
                            HorizontalAlignment = Element.ALIGN_RIGHT,
                            PaddingTop = 2
                        });
                        addCellText(string.Format("{0:#,##0.00}", det.ACUMULADO), font_texto, tableResAcum, new PdfPCellConfig
                        {
                            VerticalAlignment = Element.ALIGN_TOP,
                            HorizontalAlignment = Element.ALIGN_RIGHT,
                            PaddingTop = 2,
                            PaddingRight = 4,
                        });
                    }

                    document.Add(tableResAcum);

                    document.Add(linea);
                }

                if (data.APORTESDESPUESCESE!=null && data.APORTESDESPUESCESE.Count > 0)
                {

                    Paragraph p = new Paragraph("APORTES REGISTRADOS DESPUÉS DE LA FECHA DE CESE", font_titulo);
                    p.SpacingAfter = 5;
                    document.Add(p);

                    /************************************ TABLA RESUMEN APORTES DESPUES CESE ***************************/

                    PdfPTable tableApoDes = new PdfPTable(new float[] { 1f, 1f, 1f, 3 });
                    tableApoDes.WidthPercentage = 100f;
                    tableApoDes.DefaultCell.UseAscender = true;
                    tableApoDes.DefaultCell.UseDescender = true;
                    tableApoDes.SpacingAfter = 15;

                    addCellText("PERIODO", font_titulo, tableApoDes, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_LEFT,
                        CustomBorder = new CustomBorder(null, null, solid, solid),
                        Padding = 4
                    });

                    addCellText("DESCRIPCIÓN\nDE UGEL", font_titulo, tableApoDes, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_LEFT,
                        CustomBorder = new CustomBorder(null, null, solid, solid),
                        Padding = 4
                    });
                    addCellText("APORTE\nRECAUDADO", font_titulo, tableApoDes, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_LEFT,
                        CustomBorder = new CustomBorder(null, null, solid, solid),
                        Padding = 4
                    });
                    addCellText(" ", font_titulo, tableApoDes, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_LEFT,
                        Padding = 4
                    });

                    double totalApo = 0;
                    foreach (CuentaIndividualData.AportesDespuesCese det in data.APORTESDESPUESCESE)
                    {
                        addCellText(det.APOSEC, font_texto, tableApoDes, new PdfPCellConfig
                        {
                            VerticalAlignment = Element.ALIGN_TOP,
                            HorizontalAlignment = Element.ALIGN_LEFT,
                            PaddingTop = 2,
                            PaddingLeft = 4,
                        });
                        addCellText(det.USENOM, font_texto, tableApoDes, new PdfPCellConfig
                        {
                            VerticalAlignment = Element.ALIGN_TOP,
                            HorizontalAlignment = Element.ALIGN_LEFT,
                            PaddingTop = 2,
                            PaddingLeft = 4,
                        });
                        addCellText(string.Format("{0:#,##0.00}", det.TRANSMTO), font_texto, tableApoDes, new PdfPCellConfig
                        {
                            VerticalAlignment = Element.ALIGN_TOP,
                            HorizontalAlignment = Element.ALIGN_RIGHT,
                            PaddingTop = 2
                        });
                        addCellText(" ", font_titulo, tableApoDes, new PdfPCellConfig
                        {
                            VerticalAlignment = Element.ALIGN_TOP,
                            HorizontalAlignment = Element.ALIGN_LEFT,
                            Padding = 4
                        });

                        totalApo += det.TRANSMTO;
                    }

                    addCellText(" ", font_titulo, tableApoDes, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_LEFT,
                        CustomBorder = new CustomBorder(null, null, solid, solid),
                        Padding = 4
                    });

                    addCellText("TOTAL:", font_titulo, tableApoDes, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_RIGHT,
                        CustomBorder = new CustomBorder(null, null, solid, solid),
                    });
                    addCellText(string.Format("{0:#,##0.00}", totalApo), font_titulo, tableApoDes, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_RIGHT,
                        CustomBorder = new CustomBorder(null, null, solid, solid),
                    });
                    addCellText(" ", font_titulo, tableApoDes, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_LEFT,
                        Padding = 4
                    });

                    document.Add(tableApoDes);

                    document.Add(linea);
                }

                if (data.RESULTOTAL!=null && data.RESULTOTAL.Count > 0 && data.RESULTOTAL[0].APORTES > 0)
                {
                    Paragraph p = new Paragraph("ESTRUCTURA DE LA CUENTA", font_titulo);
                    p.SpacingAfter = 5;
                    document.Add(p);

                    /************************************ TABLA ESTRUCTURA DE A CUENTA  ***************************/

                    PdfPTable tableResumen = new PdfPTable(new float[] { 2.3f, 0.7f, 0.7f, 3 });
                    tableResumen.WidthPercentage = 100f;
                    tableResumen.DefaultCell.UseAscender = true;
                    tableResumen.DefaultCell.UseDescender = true;
                    tableResumen.SpacingAfter = 5;

                    addCellText("APORTES ACUMULADO", font_table_header, tableResumen, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_LEFT,
                        CustomBorder = new CustomBorder(solid, null, solid, null),
                        Padding = 2
                    });

                    addCellText(string.Format("{0:#,##0.00}", data.RESULTOTAL[0].APORTES), font_table_header, tableResumen, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_RIGHT,
                        CustomBorder = new CustomBorder(null, null, solid, null),
                        Padding = 2
                    });

                    addCellText(string.Format("{0:#,##0.00}", (data.RESULTOTAL[0].APORTES * 100) / data.RESULTOTAL[0].SALDO) + "%", font_table_header, tableResumen, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_RIGHT,
                        CustomBorder = new CustomBorder(null, solid, solid, null),
                        Padding = 2

                    });

                    addCellText(" ", font_table_header, tableResumen, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_LEFT,
                        CustomBorder = new CustomBorder(null, null, null, null),
                        Padding = 2
                    });

                    addCellText("RENDIMIENTO DE LOS INTERESES", font_table_header, tableResumen, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_LEFT,
                        CustomBorder = new CustomBorder(solid, null, null, null),
                        Padding = 2
                    });

                    addCellText(string.Format("{0:#,##0.00}", data.RESULTOTAL[0].INTERESES), font_table_header, tableResumen, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_RIGHT,
                        CustomBorder = new CustomBorder(null, null, null, null),
                        Padding = 2
                    });

                    addCellText(string.Format("{0:#,##0.00}", (data.RESULTOTAL[0].INTERESES * 100) / data.RESULTOTAL[0].SALDO) + "%", font_table_header, tableResumen, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_RIGHT,
                        CustomBorder = new CustomBorder(null, solid, null, null),
                        Padding = 2

                    });

                    addCellText(" ", font_table_header, tableResumen, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_LEFT,
                        CustomBorder = new CustomBorder(null, null, null, null),
                        Padding = 2
                    });

                    addCellText("RENDIMIENTO DE LOS BONUS", font_table_header, tableResumen, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_LEFT,
                        CustomBorder = new CustomBorder(solid, null, null, null),
                        Padding = 2
                    });

                    addCellText(string.Format("{0:#,##0.00}", data.RESULTOTAL[0].BONOS), font_table_header, tableResumen, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_RIGHT,
                        CustomBorder = new CustomBorder(null, null, null, solid),
                        Padding = 2
                    });

                    addCellText(string.Format("{0:#,##0.00}", (data.RESULTOTAL[0].BONOS * 100) / data.RESULTOTAL[0].SALDO) + "%", font_table_header, tableResumen, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_RIGHT,
                        CustomBorder = new CustomBorder(null, solid, null, solid),
                        Padding = 2

                    });

                    addCellText(" ", font_table_header, tableResumen, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_LEFT,
                        CustomBorder = new CustomBorder(null, null, null, null),
                        Padding = 2
                    });

                    addCellText("SALDO TOTAL DE LA CUENTA INDIVIDUAL", font_table_header, tableResumen, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_LEFT,
                        CustomBorder = new CustomBorder(solid, null, null, solid),
                        Padding = 2,
                        PaddingBottom = 4
                    });

                    addCellText(string.Format("{0:#,##0.00}", data.RESULTOTAL[0].SALDO), font_table_header, tableResumen, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_RIGHT,
                        CustomBorder = new CustomBorder(null, null, null, solid),
                        Padding = 2,
                        PaddingBottom = 4
                    });

                    addCellText("100.00%", font_table_header, tableResumen, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_RIGHT,
                        CustomBorder = new CustomBorder(null, solid, null, solid),
                        Padding = 2,
                        PaddingBottom = 4
                    });

                    addCellText(" ", font_table_header, tableResumen, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_LEFT,
                        CustomBorder = new CustomBorder(null, null, null, null),
                        Padding = 2,
                        PaddingBottom = 4
                    });


                    document.Add(tableResumen);
                                     
                }

                if (data.APLICACIONCCI!= null && data.APLICACIONCCI.Count > 0)
                {

                    /************************************ TABLA APLICACION CCI ***************************/

                    PdfPTable tableCCI = new PdfPTable(new float[] { 1.5f, 1.5f, 0.8f, 3 });
                    tableCCI.WidthPercentage = 100f;
                    tableCCI.DefaultCell.UseAscender = true;
                    tableCCI.DefaultCell.UseDescender = true;
                    tableCCI.SpacingAfter = 15;

                    addCellText("APLICACIONES DE CCI", font_titulo, tableCCI, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_LEFT,
                        CustomBorder = new CustomBorder(null, null, null, solid),
                        Padding = 4,
                        Colspan = 3
                    });
                  
                    addCellText(" ", font_titulo, tableCCI, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_LEFT,
                        Padding = 4
                    });


                    double totalcci = 0;
                    foreach (CuentaIndividualData.AplicacionCCI det in data.APLICACIONCCI)
                    {
                        addCellText("No. "+det.CODAPLICA, font_texto, tableCCI, new PdfPCellConfig
                        {
                            VerticalAlignment = Element.ALIGN_TOP,
                            HorizontalAlignment = Element.ALIGN_LEFT,
                            PaddingTop = 2,
                            PaddingLeft = 4,
                            CustomBorder = new CustomBorder(solid, null,null, null)
                        });
                        addCellText("Crédito.No. " + det.CREDID, font_texto, tableCCI, new PdfPCellConfig
                        {
                            VerticalAlignment = Element.ALIGN_TOP,
                            HorizontalAlignment = Element.ALIGN_LEFT,
                            PaddingTop = 2,
                            PaddingLeft = 4,
                            CustomBorder = new CustomBorder(null, null, null, null)
                        });
                        addCellText(string.Format("{0:#,##0.00}", det.MONAPL), font_texto, tableCCI, new PdfPCellConfig
                        {
                            VerticalAlignment = Element.ALIGN_TOP,
                            HorizontalAlignment = Element.ALIGN_RIGHT,
                            Padding = 2,
                            CustomBorder = new CustomBorder(null, solid, null, null)
                        });
                        addCellText(" ", font_titulo, tableCCI, new PdfPCellConfig
                        {
                            VerticalAlignment = Element.ALIGN_TOP,
                            HorizontalAlignment = Element.ALIGN_LEFT,
                            Padding = 2
                        });

                        totalcci += det.MONAPL;
                    }

                    addCellText("TOTAL APLICADO POR C.C.I.                     (-)", font_titulo, tableCCI, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_LEFT,
                        CustomBorder = new CustomBorder(solid, null, solid, solid),
                        Colspan = 2,
                        Padding = 4
                    });
                    addCellText(string.Format("{0:#,##0.00}", totalcci), font_titulo, tableCCI, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_RIGHT,
                        Padding = 2,
                        CustomBorder = new CustomBorder(null, solid, solid, solid),
                    });
                    addCellText(" ", font_titulo, tableCCI, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_LEFT,
                        Padding = 4
                    });

                    addCellText("NUEVO SALDO DE CUENTA INDIVIDUAL  (=)", font_titulo, tableCCI, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_LEFT,
                        CustomBorder = new CustomBorder(solid, null, solid, solid),
                        Colspan = 2,
                        Padding = 4
                    });                
                    addCellText(string.Format("{0:#,##0.00}", data.RESULTOTAL[0].SALDO - totalcci), font_titulo, tableCCI, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_RIGHT,
                        Padding = 2,
                        CustomBorder = new CustomBorder(null, solid, solid, solid),
                    });
                    addCellText(" ", font_titulo, tableCCI, new PdfPCellConfig
                    {
                        VerticalAlignment = Element.ALIGN_TOP,
                        HorizontalAlignment = Element.ALIGN_LEFT,
                        Padding = 4
                    });

                    document.Add(tableCCI);

                    document.Add(linea);
                }


                double monto_noAportes = 0;
                foreach (var item in data.NOAPORTES)
                {
                    monto_noAportes += item.MONTO_PENDIENTE;
                }

                Paragraph parag = new Paragraph("TOTAL DE APORTES NO DESCONTADOS S/ " + string.Format("{0:#,##0.00}", monto_noAportes), font_texto);
                parag.SpacingAfter = 5;
                document.Add(parag);

                parag = new Paragraph("INFORMACIÓN IMPORTANTE:", font_texto_bold_cursiva_7);
                parag.SpacingAfter = 5;
                document.Add(parag);

                parag = new Paragraph("a. Verificar los datos laborales, de no ser lo correcto actualizarlos remitiendo la resolución de nombramiento como docente al correo electrónico actuaizaciondedatos@derrama.org.pe asimismo, tener en cuenta que el monto informado en su Cuenta Individual se recalculará dependiendo de: la fecha de nombramiento, fecha de cese definitivo y la devolución o extorno de los aportes realizados", font_texto_cursiva_7);
                parag.SpacingAfter = 3;
                document.Add(parag);

                parag = new Paragraph("b. Si usted no aporta más de 3 meses consecutivos, su cuenta individual no generará rentabilidad de acuerdo con nuestros procedimientos y disposiciones vigentes", font_texto_cursiva_7);
                parag.SpacingAfter = 3;
                document.Add(parag);

                parag = new Paragraph("c. La Carta de Autorización de descuento y el estar al día en sus aportes le permite incrementar su Cuenta Individual y el derecho a los Beneficios extraordinarios por Fallecimiento e invalidez, asimismo a los servicios que brinda nuestra institución", font_texto_cursiva_7);
                parag.SpacingAfter = 3;
                document.Add(parag);

                parag = new Paragraph("c. Si tuviera alguna consulta, sírvase acercarse a cualquiera de nuestras oficinas a nivel nacional o comunicarse a los telf.: 219-0200 opción 1", font_texto_cursiva_7);
                parag.SpacingAfter = 5;
                document.Add(parag);

                parag = new Paragraph("Impreso por: " + data.RESULTADO[0].USUNOM, font_texto);
                parag.SpacingAfter = 5;
                parag.Alignment = Element.ALIGN_RIGHT;
                document.Add(parag);

                Paragraph pliqui = new Paragraph(data.CABECERA[0].LIQUIDACION, font_titulo2);
                pliqui.Alignment = Element.ALIGN_CENTER;
                pliqui.SpacingAfter = 5;
                pliqui.SpacingBefore = 5;
                document.Add(pliqui);

                document.Close();
            }
            catch (Exception ex)
            {

            }

            return outputStream;
        }
    }
}