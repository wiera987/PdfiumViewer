namespace PdfiumViewer
{
    /// <summary>
    /// Bounds rotation from portrait to landscape when the PDF page has no effective rotation.
    /// </summary>
    public enum PdfBoundsRotationFallback
    {
        None = 0,
        Clockwise = 1,
        Anticlockwise = 3
    }
}
