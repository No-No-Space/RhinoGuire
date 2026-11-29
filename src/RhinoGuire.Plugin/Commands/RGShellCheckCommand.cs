#if DEBUG
using System.Globalization;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Interop;
using System.Windows.Media;
using Rhino;
using Rhino.Commands;
using Rhino.Input;
using Rhino.UI;
using RhinoGuire.Plugin.Tools.EmptyTool;

namespace RhinoGuire.Plugin.Commands;

/// <summary>
/// Debug-only diagnostics for the plug-in shell, scriptable from the Rhino MCP (command output is returned,
/// unlike <c>run_csharp</c> output): reports the empty tool panel's size and host window, and can drive the
/// pick round trip on the selected object. <c>_-RGShellCheck _Enter</c> reports; <c>_-RGShellCheck Pick _Enter</c>
/// picks the preselected object through the panel and reports the status line.
/// </summary>
public class RGShellCheckCommand : Command
{
    public override string EnglishName => "RGShellCheck";

    protected override Result RunCommand(RhinoDoc doc, RunMode mode)
    {
        bool pick = false;
        var go = new Rhino.Input.Custom.GetOption();
        go.SetCommandPrompt("Shell check");
        go.AcceptNothing(true);
        int optPick = go.AddOption("Pick");
        int optSibling = go.AddOption("OpenBesideLayers");
        int optClose = go.AddOption("Close");
        int optResize = go.AddOption("Resize");
        int optForget = go.AddOption("ForgetSized");
        int optSnapshot = go.AddOption("Snapshot");
        var id = typeof(EmptyToolPanel).GUID;
        if (go.Get() == GetResult.Option)
        {
            int index = go.Option().Index;
            if (index == optPick) pick = true;
            else if (index == optSibling) RhinoApp.WriteLine($"RGShellCheck: OpenPanelAsSibling -> {Panels.OpenPanelAsSibling(id, PanelIds.Layers, true)}");
            else if (index == optClose) { Panels.ClosePanel(id); RhinoApp.WriteLine("RGShellCheck: closed."); return Result.Success; }
            else if (index == optResize) RhinoApp.WriteLine("RGShellCheck: resize -> " + (EmptyToolPanel.Current?.EnsureInitialSize() ?? "no panel"));
            else if (index == optSnapshot) { Snapshot(); return Result.Success; }
            else if (index == optForget) { RhinoGuirePlugIn.Instance.Store.SetString(Shell.ToolPanel.SizedKey(typeof(EmptyToolPanel)), null); RhinoApp.WriteLine("RGShellCheck: first-open flag cleared."); }
        }

        RhinoApp.WriteLine($"RGShellCheck: panel visible={Panels.IsPanelVisible(id)} selectedTab={Panels.IsPanelVisible(id, true)} dockbar={Panels.PanelDockBar(id)}");
        var panel = EmptyToolPanel.Current;
        if (panel is null)
        {
            RhinoApp.WriteLine("RGShellCheck: no docked EmptyToolPanel instance.");
            return Result.Success;
        }

        if (pick)
            panel.Pick();

        var dpi = VisualTreeHelper.GetDpi(panel);
        RhinoApp.WriteLine(string.Format(CultureInfo.InvariantCulture,
            "RGShellCheck: panel {0:0.#} x {1:0.#} DIP (min {2} x {3}), dpi scale {4}",
            panel.ActualWidth, panel.ActualHeight, panel.MinWidth, panel.MinHeight, dpi.DpiScaleX));
        RhinoApp.WriteLine($"RGShellCheck: MinWidth source {DependencyPropertyHelper.GetValueSource(panel, FrameworkElement.MinWidthProperty).BaseValueSource}, fresh instance MinWidth {new EmptyToolPanel().MinWidth}");
        var win = Window.GetWindow(panel);
        if (win != null)
            RhinoApp.WriteLine(string.Format(CultureInfo.InvariantCulture, "RGShellCheck: window {0} visible={1} at {2:0},{3:0} size {4:0}x{5:0} DIP",
                win.GetType().Name, win.IsVisible, win.Left, win.Top, win.ActualWidth, win.ActualHeight));
        DependencyObject? node = panel;
        for (int depth = 0; node != null && depth < 25; depth++)
        {
            if (node is FrameworkElement fe)
                RhinoApp.WriteLine(string.Format(CultureInfo.InvariantCulture, "RGShellCheck:   wpf[{0}] {1} {2:0.#} x {3:0.#} (W {4}, MinW {5})",
                    depth, fe.GetType().FullName, fe.ActualWidth, fe.ActualHeight, fe.Width, fe.MinWidth));
            node = VisualTreeHelper.GetParent(node) ?? LogicalTreeHelper.GetParent(node);
        }
        if (PresentationSource.FromVisual(panel) is HwndSource src)
        {
            IntPtr h = src.Handle;
            for (int depth = 0; h != IntPtr.Zero && depth < 8; depth++)
            {
                GetWindowRect(h, out var r);
                var sb = new System.Text.StringBuilder(128);
                GetClassName(h, sb, sb.Capacity);
                RhinoApp.WriteLine($"RGShellCheck:   hwnd[{depth}] {sb} {r.Right - r.Left} x {r.Bottom - r.Top} px");
                h = GetParent(h);
            }
        }
        RhinoApp.WriteLine($"RGShellCheck: status {panel.StatusLine.Kind}: {panel.StatusLine.Text}");
        RhinoApp.WriteLine($"RGShellCheck: skin {UI.SkinManager.SkinName}, theme {UI.SkinManager.ThemeMode}, dark {UI.SkinManager.IsDark}, variants [{string.Join(",", UI.SkinManager.Variants)}]");
        return Result.Success;
    }

    /// <summary>Renders fresh, never-docked EmptyToolPanels in AAJ Light and Dark to %TEMP%\RhinoGuire\snapshots.</summary>
    private static void Snapshot()
    {
        string dir = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "RhinoGuire", "snapshots");
        foreach (bool dark in new[] { false, true })
        {
            var panel = new EmptyToolPanel();
            UI.SkinManager.Detach(panel);
            UI.SkinManager.ApplySkin(panel, dark);
            string file = System.IO.Path.Combine(dir, $"empty-tool-aaj-{(dark ? "dark" : "light")}.png");
            UI.UiSnapshot.RenderToPng(panel, file, 360, 420, 1.0);
            RhinoApp.WriteLine("RGShellCheck: " + file);
        }
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct Rect32 { public int Left, Top, Right, Bottom; }

    [DllImport("user32.dll")] private static extern bool GetWindowRect(IntPtr hWnd, out Rect32 rect);
    [DllImport("user32.dll")] private static extern IntPtr GetParent(IntPtr hWnd);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetClassName(IntPtr hWnd, System.Text.StringBuilder name, int max);
}
#endif
