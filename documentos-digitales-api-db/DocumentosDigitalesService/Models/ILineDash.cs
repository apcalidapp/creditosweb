using iTextSharp.text.pdf;

namespace DocumentosDigitalesService.Models
{
    public interface ILineDash
    {
        void applyLineDash(PdfContentByte canvas);
        void setColor(int red, int green, int blue);
        void setLineaWidth(float width);
    }
}
