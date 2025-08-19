using iTextSharp.text.pdf;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DocumentosDigitales.Models
{
    public class DashedLine : LineDash
    {
        private int red = -1;
        private int green = -1;
        private int blue = -1;
        private float lineaWidth = -1;
        private float longitud_guion = 3;
        private float espacio_guion = 3;
        public void applyLineDash(PdfContentByte canvas)
        {
            if (red != -1)
                canvas.SetRGBColorStroke(red, green, blue);
            if (lineaWidth != -1)
                canvas.SetLineWidth(lineaWidth);
            canvas.SetLineDash(longitud_guion, espacio_guion);
        }
        public void setColor(int red, int green, int blue)
        {
            this.red = red;
            this.green = green;
            this.blue = blue;
        }
        public void setLineaWidth(float width)
        {
            this.lineaWidth = width;
        }
        public void setLongitudGuion(float width)
        {
            this.longitud_guion = width;
        }
        public void setEspacioGuion(float width)
        {
            this.espacio_guion = width;
        }
    }
}