using iTextSharp.text.pdf;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public interface LineDash
    {
        void applyLineDash(PdfContentByte canvas);
        void setColor(int red, int green, int blue);
        void setLineaWidth(float width);
    }
}