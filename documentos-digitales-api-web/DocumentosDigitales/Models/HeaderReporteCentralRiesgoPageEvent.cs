using iTextSharp.text.pdf;
using iTextSharp.text;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class HeaderReporteCentralRiesgoPageEvent : PdfPageEventHelper
    {
        public override void OnStartPage(PdfWriter writer, Document document)
        {
            try
            {
                string thisApp = HttpContext.Current.Request.PhysicalApplicationPath.ToString();
                Image img = Image.GetInstance(thisApp + "/img/logodmdocumento.png");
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