using iTextSharp.text;
using iTextSharp.text.pdf;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class HeaderSOPageEvent : PdfPageEventHelper
	{
		public String credito;

		public override void OnStartPage(PdfWriter writer, Document document)
		{
			Font font_titulo = FontFactory.GetFont("Helvetica", 12F, Font.BOLD);
			string thisApp = HttpContext.Current.Request.PhysicalApplicationPath.ToString();
			Image img = Image.GetInstance(thisApp + "/img/logodmdocumento.png");
			img.ScaleToFit(200, 33);

			PdfPTable table = new PdfPTable(2);
			table.WidthPercentage = 100f;
			table.DefaultCell.UseAscender = true;
			table.DefaultCell.UseDescender = true;
			table.SpacingAfter=2;

			// row 1
			PdfPCell cell = new PdfPCell(img);
			cell.Border = PdfPCell.NO_BORDER;
			cell.HorizontalAlignment = Element.ALIGN_LEFT;
			cell.VerticalAlignment = Element.ALIGN_BOTTOM;
			table.AddCell(cell);

			cell = new PdfPCell(new Phrase(credito, font_titulo));
			cell.Border = PdfPCell.NO_BORDER;
			cell.HorizontalAlignment=Element.ALIGN_RIGHT;
			cell.VerticalAlignment = Element.ALIGN_TOP;
			table.AddCell(cell);

			document.Add(table);
		}
    }
}