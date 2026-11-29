using System.Drawing;
using System.Reflection;
using Rhino.UI;

namespace RhinoGuire.Plugin.Shell;

/// <summary>
/// Gives a panel's dock bar a usable size on first open.
/// </summary>
/// <remarks>
/// <para>Why this exists (WP-1C finding, docs/port/SPIKE.md "Panel size on first open"): Rhino 8 hosts a WPF panel
/// inside an Eto <c>NativeControlHost</c>. Eto's <c>WpfFrameworkElement.SetSize</c> overwrites the element's
/// <c>MinWidth</c>/<c>MinHeight</c> with Eto's own preferred size (none), so the minimum size Rhino would otherwise
/// read (<c>StackedDialogPageService.TryGetControlMinimumSize</c>) is lost and a new panel opens about 190 × 173 DIP.
/// RhinoCommon has no public way to size a dock bar.</para>
/// <para>RhinoWindows' <c>DockBar</c> class (public type, internal lookup <c>FromDictionary</c>) can: <c>ResizeFloating</c>
/// for a floating bar and <c>Sizes.DockedRightOrLeft</c> for a bar docked at a side. It is reached by reflection and
/// every step is guarded: if Rhino changes it, the panel simply keeps Rhino's size.</para>
/// </remarks>
public static class DockBarSizer
{
    /// <summary>
    /// Makes the dock bar holding <paramref name="panelId"/> at least <paramref name="widthPx"/> × <paramref name="heightPx"/>
    /// pixels (height applies to floating bars only). Returns what was done, for logs.
    /// </summary>
    public static string EnsureSize(Guid panelId, int widthPx, int heightPx)
    {
        try
        {
            Guid barId = Panels.PanelDockBar(panelId);
            if (barId == Guid.Empty) return "no dock bar";

            var dockBarType = AppDomain.CurrentDomain.GetAssemblies()
                .FirstOrDefault(a => a.GetName().Name == "RhinoWindows")?
                .GetType("RhinoWindows.Controls.DockBar");
            var fromDictionary = dockBarType?.GetMethod("FromDictionary", BindingFlags.Static | BindingFlags.NonPublic | BindingFlags.Public);
            object? bar = fromDictionary?.Invoke(null, new object[] { barId });
            if (bar is null) return "dock bar not found";

            bool floating = (bool)(dockBarType!.GetProperty("IsFloating")?.GetValue(bar) ?? false);
            bool vertical = (bool)(dockBarType.GetProperty("IsDockedVertically")?.GetValue(bar) ?? false);
            object? sizes = dockBarType.GetProperty("Sizes")?.GetValue(bar);
            if (sizes is null) return "no sizes";

            if (floating)
            {
                var current = (Size)(sizes.GetType().GetProperty("Floating")?.GetValue(sizes) ?? Size.Empty);
                var target = new Size(Math.Max(current.Width, widthPx), Math.Max(current.Height, heightPx));
                if (target == current) return $"floating {current.Width}x{current.Height} px, large enough";
                dockBarType.GetMethod("ResizeFloating")?.Invoke(bar, new object[] { target });
                return $"floating {current.Width}x{current.Height} -> {target.Width}x{target.Height} px";
            }
            if (vertical)
            {
                var prop = sizes.GetType().GetProperty("DockedRightOrLeft");
                var current = (Size)(prop?.GetValue(sizes) ?? Size.Empty);
                if (current.Width >= widthPx) return $"docked {current.Width} px wide, large enough";
                prop?.SetValue(sizes, new Size(widthPx, current.Height));
                dockBarType.GetMethod("RecalcRhinoLayout", BindingFlags.Static | BindingFlags.Public, Type.EmptyTypes)?.Invoke(null, null);
                return $"docked width {current.Width} -> {widthPx} px";
            }
            return "docked top/bottom, left as is";
        }
        catch (Exception ex)
        {
            return "failed: " + (ex.InnerException ?? ex).Message;
        }
    }
}
