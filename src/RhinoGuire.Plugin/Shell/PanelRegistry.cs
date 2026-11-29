using System.Drawing;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using Rhino.PlugIns;
using Rhino.Runtime;
using Rhino.UI;
using RhinoGuire.UI.Controls;

namespace RhinoGuire.Plugin.Shell;

/// <summary>Registers every <see cref="ToolPanelAttribute"/> panel of the plug-in with Rhino, with its Lucide icon.</summary>
public static class PanelRegistry
{
    /// <summary>Panels registered so far: type → caption.</summary>
    public static IReadOnlyDictionary<Type, string> Registered => _registered;

    private static readonly Dictionary<Type, string> _registered = new();

    /// <summary>Registers every panel type in <paramref name="assembly"/> (default: the plug-in assembly).</summary>
    public static void RegisterAll(PlugIn plugIn, Assembly? assembly = null)
    {
        assembly ??= typeof(PanelRegistry).Assembly;
        foreach (var type in assembly.GetTypes())
        {
            var attr = type.GetCustomAttribute<ToolPanelAttribute>();
            if (attr is null || type.IsAbstract || !typeof(ToolPanel).IsAssignableFrom(type)) continue;
#if !DEBUG
            if (attr.DebugOnly) continue;
#endif
            if (type.GetCustomAttribute<GuidAttribute>() is null)
                throw new InvalidOperationException($"{type.Name} needs a [Guid] to be registered as a panel.");
            if (type.GetConstructor(new[] { typeof(uint) }) is null)
                throw new InvalidOperationException($"{type.Name} needs a (uint documentSerialNumber) constructor.");

            Panels.RegisterPanel(plugIn, type, attr.Caption, PanelIcons.FromLucide(attr.Icon));
            _registered[type] = attr.Caption;
        }
    }
}

/// <summary>Panel tab icons drawn from the Lucide set, so panel icons match the icons inside panels.</summary>
public static class PanelIcons
{
    /// <summary>
    /// Renders <paramref name="kind"/> to a <see cref="System.Drawing.Icon"/> of <paramref name="size"/> pixels,
    /// in a neutral grey that reads on Rhino's light and dark chrome.
    /// </summary>
    public static System.Drawing.Icon FromLucide(IconKind kind, int size = 32)
    {
        bool dark = HostUtils.RunningInDarkMode;
        var brush = new SolidColorBrush(dark ? System.Windows.Media.Color.FromRgb(0xD0, 0xD0, 0xD0) : System.Windows.Media.Color.FromRgb(0x3A, 0x3A, 0x3A));
        brush.Freeze();

        var visual = new DrawingVisual();
        using (var dc = visual.RenderOpen())
        {
            double pad = size / 12.0;
            UI.Controls.Icon.Draw(dc, kind, brush, new Rect(pad, pad, size - 2 * pad, size - 2 * pad), Math.Max(1.5, size / 12.0));
        }
        var rtb = new RenderTargetBitmap(size, size, 96, 96, PixelFormats.Pbgra32);
        rtb.Render(visual);

        var encoder = new PngBitmapEncoder();
        encoder.Frames.Add(BitmapFrame.Create(rtb));
        using var ms = new MemoryStream();
        encoder.Save(ms);
        ms.Position = 0;
        using var bmp = new Bitmap(ms);
        // Icon.FromHandle does not own the HICON; panel icons live for the session, so the handle is kept.
        return System.Drawing.Icon.FromHandle(bmp.GetHicon());
    }
}
