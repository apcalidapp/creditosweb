using iTextSharp.text;
using iTextSharp.text.pdf;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class HeaderPAPageEventMinedu : PdfPageEventHelper
    {
        public override void OnStartPage(PdfWriter writer, Document document)
        {
            try
            {
                string thisApp = HttpContext.Current.Request.PhysicalApplicationPath.ToString();
                Image img = Image.GetInstance(thisApp + "/img/logominedu.bmp");
                img.ScaleToFit(200, 33);
                document.Add(img);
            }
            catch (Exception ex)
            {
                throw ex;
            }
        }
    }
}