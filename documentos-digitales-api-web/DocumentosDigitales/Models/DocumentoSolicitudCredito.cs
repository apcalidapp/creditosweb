using iTextSharp.text;
using iTextSharp.text.pdf;
using System;
using System.IO;

namespace DocumentosDigitales.Models
{
	public class DocumentoSolicitudCredito
    {
		public MemoryStream crearSolicitudPdf(SolicitudEntity solicitud, bool facial = false)
		{
			MemoryStream arrayOutputStream_o = new MemoryStream();
			Document document = new Document(PageSize.A4);
			try
			{
				//BaseColor color = new BaseColor(0, 114, 188);
				LineDash solid = new SolidLine();
				//solid.setColor(color.getRed(), color.getGreen(), color.getBlue());
				solid.setLineaWidth(0.7f);

				document.SetMargins(40, 40, 20, 20);
				PdfWriter writer = PdfWriter.GetInstance(document, arrayOutputStream_o);
				HeaderSOPageEvent pageEvent = new HeaderSOPageEvent();
				pageEvent.credito = "CRÉDITO N° " + solicitud.CREDID;
				writer.PageEvent = pageEvent;
				document.Open();

				Font font_titulo = FontFactory.GetFont("Helvetica", 15F, Font.BOLD);
				Font font_texto = FontFactory.GetFont("Helvetica", 10F, Font.NORMAL);
				Font font_texto_bold = FontFactory.GetFont("Helvetica", 10F, Font.BOLD);
				Font font_texto_9 = FontFactory.GetFont("Helvetica", 9F, Font.NORMAL);
				Font font_texto_10 = FontFactory.GetFont("Helvetica", 10F, Font.NORMAL);
				Font font_texto_8 = FontFactory.GetFont("Helvetica", 8F, Font.NORMAL);

                Paragraph parrafo = new Paragraph("SOLICITUD DE CRÉDITO DE CONSUMO", font_titulo);
				parrafo.Alignment = Element.ALIGN_CENTER;
				parrafo.SpacingAfter = 2;
				document.Add(parrafo);

				Paragraph parrafo2 = new Paragraph("N° " + solicitud.IDEVAL, font_titulo);
				parrafo2.Alignment = Element.ALIGN_CENTER;
				parrafo2.SpacingAfter = 15;
				document.Add(parrafo2);


				float[] columnWidths_mensaje = { 3, 2, 2, 3, 7 };
				PdfPTable table = new PdfPTable(columnWidths_mensaje);
				table.WidthPercentage = 100f;
				table.DefaultCell.UseAscender = true;
				table.DefaultCell.UseDescender = true;
				table.SpacingAfter = 2;

				PdfPCell cell = new PdfPCell(new Phrase("Fecha de Solicitud", font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.PaddingLeft = 4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase(solicitud.FECEVAL, font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.PaddingLeft = 4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase("", font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase("Canal de Atención", font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase(solicitud.OFICINA, font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.PaddingLeft = 4;
				table.AddCell(cell);


				document.Add(table);

				table = new PdfPTable(16);
				table.WidthPercentage = 100f;
				table.DefaultCell.UseAscender = true;
				table.DefaultCell.UseDescender = true;
				table.SpacingAfter = 5;

				cell = new PdfPCell();
				cell.Border = PdfPCell.NO_BORDER;
				cell.FixedHeight = 5;
				cell.CellEvent = new CustomBorder(null, null, null, null);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_MIDDLE;
				cell.Colspan = 16;
				table.AddCell(cell);

				//Linea 1
				cell = new PdfPCell(new Phrase("1. INFORMACIÓN PERSONAL DEL DOCENTE", font_texto_bold));
				cell.Border = PdfPCell.NO_BORDER;
				cell.FixedHeight=20;
				cell.CellEvent = new CustomBorder(solid, null, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_MIDDLE;
				cell.Colspan=8;
				cell.PaddingLeft=5;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase("", font_texto_bold));
				cell.Border = PdfPCell.NO_BORDER;
				cell.FixedHeight=20;
				cell.CellEvent = new CustomBorder(null, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_RIGHT;
				cell.VerticalAlignment = Element.ALIGN_MIDDLE;
				cell.Colspan=8;
				cell.PaddingRight=15;
				table.AddCell(cell);


				// Linea 2
				cell = new PdfPCell(new Phrase("Apellidos y Nombres", font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.FixedHeight=15;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=4;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase(solicitud.ASOAPENOMDNI, font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=14;
				cell.PaddingLeft=4;
				table.AddCell(cell);


				// Linea 3
				cell = new PdfPCell(new Phrase("Fecha de Nacimiento", font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.FixedHeight=15;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=4;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase(solicitud.ASOFECNAC, font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=3;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase("Sexo", font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=1;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase(solicitud.SEXO, font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=3;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase("Estado Civil", font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=2;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase(solicitud.ESTADOCIVIL, font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=4;
				cell.PaddingLeft=4;
				table.AddCell(cell);


				// Linea 4
				cell = new PdfPCell(new Phrase("DNI / Carnet Extranjería", font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.FixedHeight=15;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan = 4;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase(solicitud.ASODNI, font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=4;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase("Régimen de Pensión", font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=4;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase(solicitud.REGIMENPENSION, font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=4;
				cell.PaddingLeft=4;
				table.AddCell(cell);


				// Linea 5
				cell = new PdfPCell(new Phrase("Tipo de Docente", font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.FixedHeight=15;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=4;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase(solicitud.TIPODOCENTE, font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=4;
				cell.PaddingLeft = 4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase("Código Modular", font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=4;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase(solicitud.ASOCODMOD, font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=4;
				cell.PaddingLeft=4;
				table.AddCell(cell);


				// Linea 6
				cell = new PdfPCell(new Phrase("Dirección Domiciliaria", font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.FixedHeight=15;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=4;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase(solicitud.ASODIR, font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=12;
				cell.PaddingLeft=4;
				table.AddCell(cell);


				// Linea 7
				cell = new PdfPCell(new Phrase("Distrito", font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, null);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=7;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase("Provincia", font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, null);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=5;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase("Departamento", font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, null);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=4;
				cell.PaddingLeft = 4;
				table.AddCell(cell);


				// Linea 8
				cell = new PdfPCell(new Phrase(solicitud.DISTRITO, font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, null, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=7;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase(solicitud.PROVINCIA, font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, null, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=5;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase(solicitud.DEPARTAMENTO, font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, null, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=4;
				cell.PaddingLeft=4;
				table.AddCell(cell);


				// Linea 9
				cell = new PdfPCell(new Phrase("Referencia Domicilio", font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.FixedHeight=15;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=4;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase(solicitud.REFERENCIADOM, font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=12;
				cell.PaddingLeft=4;
				table.AddCell(cell);


				// Linea 10
				cell = new PdfPCell(new Phrase("Correo Electrónico", font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.FixedHeight=15;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=4;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase(solicitud.CORREOENVIO, font_texto_9));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=6;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase("Teléfono(s)", font_texto_10));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=2;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase(solicitud.CELULAR, font_texto_9));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=2;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase(solicitud.TELEFONO2, font_texto_9));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=2;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				document.Add(table);

				table = new PdfPTable(16);
				table.WidthPercentage = 100f;
				table.DefaultCell.UseAscender = true;
				table.DefaultCell.UseDescender = true;
				table.SpacingAfter = 5;

				cell = new PdfPCell();
				cell.Border = PdfPCell.NO_BORDER;
				cell.FixedHeight=5;
				cell.CellEvent = new CustomBorder(null, null, null, null);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_MIDDLE;
				cell.Colspan=16;
				table.AddCell(cell);

				//Linea 1
				cell = new PdfPCell(new Phrase("2. INFORMACIÓN LABORAL DEL DOCENTE", font_texto_bold));
				cell.Border = PdfPCell.NO_BORDER;
				cell.FixedHeight=20;
				cell.CellEvent = new CustomBorder(solid, null, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_MIDDLE;
				cell.Colspan=8;
				cell.PaddingLeft=5;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase("", font_texto_bold));
				cell.Border = PdfPCell.NO_BORDER;
				cell.FixedHeight=20;
				cell.CellEvent = new CustomBorder(null, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_RIGHT;
				cell.VerticalAlignment = Element.ALIGN_MIDDLE;
				cell.Colspan=9;
				cell.PaddingRight=15;
				table.AddCell(cell);


				// Linea 2
				cell = new PdfPCell(new Phrase("Institución Educativa", font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.FixedHeight=15;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=4;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase(solicitud.LABORALNOMBRE, font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=14;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				// Linea 3
				cell = new PdfPCell(new Phrase("Dirección de I.E.", font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.FixedHeight=15;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=4;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase(solicitud.LABORALDIR, font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=12;
				cell.PaddingLeft=4;
				table.AddCell(cell);


				// Linea 4
				cell = new PdfPCell(new Phrase("Distrito", font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, null);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=7;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase("Provincia", font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, null);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=5;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase("Departamento", font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, null);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=4;
				cell.PaddingLeft=4;
				table.AddCell(cell);


				// Linea 5
				cell = new PdfPCell(new Phrase(solicitud.DISTRITOLAB, font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, null, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=7;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase(solicitud.PROVINCIALAB, font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, null, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=5;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase(solicitud.DEPARTAMENTOLAB, font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, null, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=4;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				// Linea 6
				cell = new PdfPCell(new Phrase("Referencia I.E.", font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.FixedHeight=15;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=4;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase(solicitud.REFERENCIALAB, font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=12;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				// Linea 7
				cell = new PdfPCell(new Phrase("Código Modular I.E.", font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.FixedHeight=15;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=4;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase(solicitud.CODMODLAB, font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=4;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase("Teléfono", font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=4;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase(solicitud.TELEFONOLAB, font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=4;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				// Linea 8
				cell = new PdfPCell(new Phrase("Unidad de Proceso", font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.FixedHeight=15;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=4;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase(solicitud.UPRONOM, font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=12;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				// Linea 9
				PdfPCell cell_c_9_1 = new PdfPCell(new Phrase("Unidad de Pago", font_texto));
				cell_c_9_1.Border = PdfPCell.NO_BORDER;
				cell_c_9_1.FixedHeight=15;
				cell_c_9_1.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell_c_9_1.HorizontalAlignment = Element.ALIGN_LEFT;
				cell_c_9_1.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell_c_9_1.Colspan=4;
				cell_c_9_1.PaddingLeft=4;
				table.AddCell(cell_c_9_1);

				cell = new PdfPCell(new Phrase(solicitud.UPAGONOM, font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=12;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				// Linea 10
				cell = new PdfPCell(new Phrase("DRE/UGEL", font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.FixedHeight=15;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=4;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase(solicitud.UGELNOM, font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=12;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				document.Add(table);

				table = new PdfPTable(16);
				table.WidthPercentage = 100f;
				table.DefaultCell.UseAscender = true;
				table.DefaultCell.UseDescender = true;
				table.SpacingAfter = 5;

				cell = new PdfPCell();
				cell.Border = PdfPCell.NO_BORDER;
				cell.FixedHeight=5;
				cell.CellEvent = new CustomBorder(null, null, null, null);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_MIDDLE;
				cell.Colspan=16;
				table.AddCell(cell);

				//Linea 1
				cell = new PdfPCell(new Phrase("3. CAPACIDAD DE PAGO DEL DOCENTE", font_texto_bold));
				cell.Border = PdfPCell.NO_BORDER;
				cell.FixedHeight=20;
				cell.CellEvent = new CustomBorder(solid, null, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_MIDDLE;
				cell.Colspan=9;
				cell.PaddingLeft=5;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase("", font_texto_bold));
				cell.Border = PdfPCell.NO_BORDER;
				cell.FixedHeight=20;
				cell.CellEvent = new CustomBorder(null, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_RIGHT;
				cell.VerticalAlignment = Element.ALIGN_MIDDLE;
				cell.Colspan=9;
				cell.PaddingRight=15;
				table.AddCell(cell);


				// Linea 2
				cell = new PdfPCell(new Phrase("Ingreso Bruto  S/", font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.FixedHeight=15;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=4;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", solicitud.INGRESOBRUTO), font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=4;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase("Descuentos  S/", font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=4;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", solicitud.DESCUENTOS), font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=4;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				// Linea 3
				cell = new PdfPCell(new Phrase("Ingreso Líquido  S/", font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.FixedHeight=15;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=4;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", solicitud.INGRESOLIQUIDO), font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=4;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase("Cuota Máxima de Pago  S/", font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=4;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", solicitud.CUOTAMAXIMA), font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=4;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				document.Add(table);

				table = new PdfPTable(16);
				table.WidthPercentage = 100f;
				table.DefaultCell.UseAscender = true;
				table.DefaultCell.UseDescender = true;
				table.SpacingAfter=5;

				cell = new PdfPCell();
				cell.Border = PdfPCell.NO_BORDER;
				cell.FixedHeight=5;
				cell.CellEvent = new CustomBorder(null, null, null, null);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_MIDDLE;
				cell.Colspan=16;
				table.AddCell(cell);

				//Linea 1
				cell = new PdfPCell(new Phrase("4. SOLICITUD DEL DOCENTE", font_texto_bold));
				cell.Border = PdfPCell.NO_BORDER;
				cell.FixedHeight=20;
				cell.CellEvent = new CustomBorder(solid, null, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_MIDDLE;
				cell.Colspan=9;
				cell.PaddingLeft=5;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase("", font_texto_bold));
				cell.Border = PdfPCell.NO_BORDER;
				cell.FixedHeight=20;
				cell.CellEvent = new CustomBorder(null, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_RIGHT;
				cell.VerticalAlignment = Element.ALIGN_MIDDLE;
				cell.Colspan=9;
				cell.PaddingRight=15;
				table.AddCell(cell);


				// Linea 2
				cell = new PdfPCell(new Phrase("Tipo de Crédito", font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.FixedHeight=15;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=3;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase(solicitud.TIPOCREDITO, font_texto_9));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=5;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase("Tipo de Desembolso", font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=4;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase(solicitud.TIPODESEMBOLSO, font_texto_9));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=4;
				cell.PaddingLeft=4;
				table.AddCell(cell);


				// Linea 3
				cell = new PdfPCell(new Phrase("Monto Solicitado  S/", font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.FixedHeight=15;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=3;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase(string.Format("{0:#,##0.00}", solicitud.MONTOSOL), font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=5;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase("Número de Cuotas Solicitadas", font_texto_9));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=4;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase(""+solicitud.NUMEROCUOTAS, font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=4;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				document.Add(table);

				table = new PdfPTable(16);
				table.WidthPercentage = 100f;
				table.DefaultCell.UseAscender = true;
				table.DefaultCell.UseDescender = true;
				table.SpacingAfter = 5;

				cell = new PdfPCell();
				cell.Border = PdfPCell.NO_BORDER;
				cell.FixedHeight=5;
				cell.CellEvent = new CustomBorder(null, null, null, null);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_MIDDLE;
				cell.Colspan=16;
				table.AddCell(cell);

				//Linea 1
				cell = new PdfPCell(new Phrase("5. RESULTADO DE SOLICITUD DE EVALUACION", font_texto_bold));
				cell.Border = PdfPCell.NO_BORDER;
				cell.FixedHeight=20;
				cell.CellEvent = new CustomBorder(solid, null, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_MIDDLE;
				cell.Colspan=9;
				cell.PaddingLeft=5;
				table.AddCell(cell);

				cell = new PdfPCell(new Phrase("", font_texto_bold));
				cell.Border = PdfPCell.NO_BORDER;
				cell.FixedHeight=20;
				cell.CellEvent = new CustomBorder(null, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_RIGHT;
				cell.VerticalAlignment = Element.ALIGN_MIDDLE;
				cell.Colspan=9;
				cell.PaddingRight=15;
				table.AddCell(cell);


				//Linea 2
				cell = new PdfPCell(new Phrase(solicitud.RESULTADO, font_texto));
				cell.Border = PdfPCell.NO_BORDER;
				cell.FixedHeight=20;
				cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=16;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				//Linea 3
				cell = new PdfPCell(new Phrase("El Docente declara que la información proporcionada y los documentos presentados son exactos y veraces.", font_texto_9));
				cell.Border = PdfPCell.NO_BORDER;
				cell.FixedHeight=20;
				cell.CellEvent = new CustomBorder(null, null, null, null);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=16;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				//Linea 4
				cell = new PdfPCell(new Phrase("El presente documento tiene carácter de Declaración  Jurada de acuerdo a lo dispuesto en el art.179 -  Ley 26702 (SBS).", font_texto_9));
				cell.Border = PdfPCell.NO_BORDER;
				cell.CellEvent = new CustomBorder(null, null, null, null);
				cell.HorizontalAlignment = Element.ALIGN_LEFT;
				cell.VerticalAlignment = Element.ALIGN_BOTTOM;
				cell.Colspan=16;
				cell.PaddingLeft=4;
				table.AddCell(cell);

				document.Add(table);


				//Tabla evaluador
                float[] columnWidthsEval = { 3f };
                PdfPTable tableEval = new PdfPTable(columnWidthsEval);
                tableEval.WidthPercentage = 100f;
                tableEval.DefaultCell.UseAscender = true;
                tableEval.DefaultCell.UseDescender = true;
                tableEval.HorizontalAlignment = Element.ALIGN_LEFT;
				               

				//linea 2	--INSERTANDO FIRMA DIGITAL
				if (solicitud.TIPOCANAL == 3 || solicitud.TIPOCANAL == 4)
				{
					
					//linea 1
                    Image imageX = null;
					if (solicitud.FIRMA_DIG_GG != null)
					{
						imageX = Image.GetInstance(solicitud.FIRMA_DIG_GG);
						imageX.ScaleToFit(200, 50);
						cell = new PdfPCell(imageX);
					}
					else
					{
						cell = new PdfPCell();
					}

                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.CellEvent = new CustomBorder(null, null, null, solid);
                    cell.FixedHeight = 60;
                    tableEval.AddCell(cell);

                    //linea 3
                    cell = new PdfPCell(new Phrase("V°B° del Rep. de la Entidad", font_texto_9));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_CENTER;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.CellEvent = new CustomBorder(null, null, solid, null);
                    tableEval.AddCell(cell);

                }
				else
				{
                    //linea 1
                    cell = new PdfPCell(new Phrase("FIRMA Y SELLO DEL EVALUADOR", font_texto_bold));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.FixedHeight = 20;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.HorizontalAlignment = Element.ALIGN_MIDDLE;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    cell.PaddingLeft = 15;
                    tableEval.AddCell(cell);

                    //linea 2
                    Image imageX = null;
					if (solicitud.FIRMADIGN1 != null)
					{
						imageX = Image.GetInstance(solicitud.FIRMADIGN1);
						imageX.ScaleToFit(200, 70);
						cell = new PdfPCell(imageX);
					}
					else
					{
						cell = new PdfPCell(new Phrase(" ", font_texto));
					}

                    cell.Border = PdfPCell.NO_BORDER;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.FixedHeight = 100;
                    tableEval.AddCell(cell);

                    //linea 3
                    cell = new PdfPCell(new Phrase(solicitud.USUARIOEVALUADOR + "\nFecha y Hora: " + solicitud.FECHAHORAEVALUADOR, font_texto_8));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    tableEval.AddCell(cell);
                }

                


				//tabla pie
                float[] columnWidthspie = { 5.5f, 0.7f, 4f };
                PdfPTable tablePie = new PdfPTable(columnWidthspie);
                tablePie.WidthPercentage = 100f;
                tablePie.DefaultCell.UseAscender = true;
                tablePie.DefaultCell.UseDescender = true;

                if (!facial)
				{
                    float[] columnWidthsDocente = { 5.5f, 2f, 4 };
                    PdfPTable tableDocente = new PdfPTable(columnWidthsDocente);
                    tableDocente.WidthPercentage = 100f;
                    tableDocente.DefaultCell.UseAscender = true;
                    tableDocente.DefaultCell.UseDescender = true;
                    tableDocente.SpacingAfter = 10;
                    tableDocente.HorizontalAlignment = Element.ALIGN_LEFT;

                    //Linea 1
                    cell = new PdfPCell(new Phrase("FIRMA Y HUELLA DACTILAR DEL DOCENTE", font_texto_bold));
					cell.Border = PdfPCell.NO_BORDER;
					cell.FixedHeight = 20;
					cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
					cell.HorizontalAlignment = Element.ALIGN_CENTER;
					cell.VerticalAlignment = Element.ALIGN_MIDDLE;
					cell.Colspan = 3;
                    tableDocente.AddCell(cell);

                    //Linea 2
                    cell = new PdfPCell(new Phrase(" ", font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.FixedHeight = 80;
                    cell.Colspan = 2;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    tableDocente.AddCell(cell);

                    cell = new PdfPCell(new Phrase(" ", font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.FixedHeight = 100;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    tableDocente.AddCell(cell);

                    //Linea 3
                    cell = new PdfPCell(new Phrase(solicitud.NOMBRESDNI + "\nDNI: " + solicitud.ASODNI, font_texto_8));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, solid, solid, solid);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    cell.FixedHeight = 10;
                    cell.Colspan = 3;
                    tableDocente.AddCell(cell);


                    //imprimir tabla final
                    cell = new PdfPCell(tableDocente);
					tablePie.AddCell(cell);

                    cell = new PdfPCell(new Phrase(" ", font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    tablePie.AddCell(cell);

                    cell = new PdfPCell(tableEval);
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    tablePie.AddCell(cell);
                }
				else
				{
                    Image image = Image.GetInstance(solicitud.FOTO);
                    image.ScaleToFit(50, 200);

                    float[] column_widths = { 3, 1 };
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
                    cell.Rowspan = 5;
                    cell.Padding = 2;
                    table_imagen.AddCell(cell);

                    cell = new PdfPCell(new Phrase(solicitud.ASOAPENOMDNI, font_texto_10));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, null, null, null);
                    table_imagen.AddCell(cell);

                    cell = new PdfPCell(new Phrase("DNI : " + solicitud.ASODNI, font_texto_10));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, null, null, null);
                    table_imagen.AddCell(cell);

                    cell = new PdfPCell(new Phrase(solicitud.TOKEN, font_texto_10));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, null, null, null);
                    table_imagen.AddCell(cell);

                    cell = new PdfPCell(new Phrase(solicitud.FECREG_FIRMA_BIO, font_texto_10));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(solid, null, null, solid);
                    table_imagen.AddCell(cell);

                    cell = new PdfPCell(new Phrase("FIRMA DEL QUE AUTORIZA", font_texto_9));
                    cell.Border = PdfPCell.NO_BORDER;
					cell.Colspan = 2;
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_CENTER;
                    table_imagen.AddCell(cell);


                    //imprimir tabla final
                    cell = new PdfPCell(table_imagen);
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_MIDDLE;
                    tablePie.AddCell(cell);

                    cell = new PdfPCell(new Phrase(" ", font_texto));
                    cell.Border = PdfPCell.NO_BORDER;
                    cell.CellEvent = new CustomBorder(null, null, null, null);
                    cell.HorizontalAlignment = Element.ALIGN_LEFT;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    tablePie.AddCell(cell);

                    cell = new PdfPCell(tableEval);
                    cell.HorizontalAlignment = Element.ALIGN_CENTER;
                    cell.VerticalAlignment = Element.ALIGN_BOTTOM;
                    tablePie.AddCell(cell);                    
                }

                document.Add(tablePie);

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