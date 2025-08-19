using iTextSharp.text;
using iTextSharp.text.pdf;

namespace DocumentosDigitalesService.Models
{
    public class CustomBorder : IPdfPCellEvent
    {
        protected ILineDash left;
        protected ILineDash right;
        protected ILineDash top;
        protected ILineDash bottom;

        public CustomBorder(ILineDash left, ILineDash right, ILineDash top, ILineDash bottom)
        {
            this.left = left;
            this.right = right;
            this.top = top;
            this.bottom = bottom;
        }
        public void CellLayout(PdfPCell cell, Rectangle position, PdfContentByte[] canvases)
        {
            PdfContentByte canvas = canvases[PdfPTable.LINECANVAS];
            if (top != null)
            {
                canvas.SaveState();
                top.applyLineDash(canvas);
                canvas.MoveTo(position.Right, position.Top);
                canvas.LineTo(position.Left, position.Top);
                canvas.Stroke();
                canvas.RestoreState();
            }
            if (bottom != null)
            {
                canvas.SaveState();
                bottom.applyLineDash(canvas);
                canvas.MoveTo(position.Right, position.Bottom);
                canvas.LineTo(position.Left, position.Bottom);
                canvas.Stroke();
                canvas.RestoreState();
            }
            if (right != null)
            {
                canvas.SaveState();
                right.applyLineDash(canvas);
                canvas.MoveTo(position.Right, position.Top);
                canvas.LineTo(position.Right, position.Bottom);
                canvas.Stroke();
                canvas.RestoreState();
            }
            if (left != null)
            {
                canvas.SaveState();
                left.applyLineDash(canvas);
                canvas.MoveTo(position.Left, position.Top);
                canvas.LineTo(position.Left, position.Bottom);
                canvas.Stroke();
                canvas.RestoreState();
            }
        }
    }
}