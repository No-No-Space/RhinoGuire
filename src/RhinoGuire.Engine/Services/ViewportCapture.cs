using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.Versioning;
using Rhino;

namespace RhinoGuire.Engine.Services;

/// <summary>
/// Viewport capture to PNG (Chivito "Capture viewport", CutFillReport): the active view's current look,
/// at its current size unless a size is given.
/// </summary>
[SupportedOSPlatform("windows")]
public static class ViewportCapture
{
    /// <summary>
    /// Captures the active view of <paramref name="doc"/> to <paramref name="path"/> (PNG).
    /// Returns the pixel size written, or null when there is no active view or the capture failed.
    /// </summary>
    public static Size? CaptureActiveViewToPng(RhinoDoc doc, string path, Size? size = null)
    {
        var view = doc.Views.ActiveView;
        if (view is null) return null;
        var target = size ?? view.ActiveViewport.Size;
        using Bitmap? bmp = view.CaptureToBitmap(target);
        if (bmp is null) return null;
        string? folder = Path.GetDirectoryName(Path.GetFullPath(path));
        if (!string.IsNullOrEmpty(folder)) Directory.CreateDirectory(folder);
        bmp.Save(path, ImageFormat.Png);
        return bmp.Size;
    }
}
