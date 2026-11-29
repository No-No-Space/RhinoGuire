using System.Windows;
using System.Windows.Controls;
using Rhino;
using RhinoGuire.UI;
using RhinoGuire.UI.Controls;

namespace RhinoGuire.Plugin.Shell;

/// <summary>
/// Registers a tool panel with Rhino: its tab caption and Lucide icon. Put it on a <see cref="ToolPanel"/>
/// subclass that also carries a <c>[Guid]</c>; <see cref="PanelRegistry"/> registers every such class at load.
/// </summary>
[AttributeUsage(AttributeTargets.Class, Inherited = false)]
public sealed class ToolPanelAttribute : Attribute
{
    public ToolPanelAttribute(string caption, IconKind icon)
    {
        Caption = caption;
        Icon = icon;
    }

    /// <summary>Tab caption shown by Rhino.</summary>
    public string Caption { get; }

    /// <summary>Tab icon.</summary>
    public IconKind Icon { get; }

    /// <summary>Registered in Debug builds only (developer panels).</summary>
    public bool DebugOnly { get; set; }
}

/// <summary>
/// Base class of every tool panel: a WPF <see cref="UserControl"/> hosted by Rhino as a dockable panel.
/// </summary>
/// <remarks>
/// <list type="bullet">
/// <item>Skinned with <see cref="SkinManager.Attach"/>, so <c>RGOptions</c> and Rhino's dark mode re-skin it live.
/// Panel XAML uses only skin-contract keys through <c>{DynamicResource}</c>.</item>
/// <item><b>Initial size.</b> Rhino reads a WPF panel's <see cref="FrameworkElement.MinWidth"/> and
/// <see cref="FrameworkElement.MinHeight"/> once, when it creates the panel, and uses them as the dock bar's
/// minimum size (RhinoWindows <c>StackedDialogPageService.TryGetControlMinimumSize</c>). Without them a new panel
/// opens about 190 × 173 px. The constructor sets them from <see cref="InitialWidth"/> / <see cref="InitialHeight"/>;
/// see docs/port/SPIKE.md, "Panel size on first open".</item>
/// <item>Rhino constructs the panel with the <c>(uint documentSerialNumber)</c> constructor; subclasses must declare it.
/// The parameterless constructor is for off-screen snapshots (<see cref="UiSnapshot"/>).</item>
/// </list>
/// </remarks>
public abstract class ToolPanel : UserControl
{
    /// <summary>Default minimum (and therefore first-open) width in DIPs: AAJ's 40 px controls need about 340.</summary>
    public const double DefaultInitialWidth = 360;

    /// <summary>Default minimum height in DIPs.</summary>
    public const double DefaultInitialHeight = 480;

    protected ToolPanel(uint documentSerialNumber)
    {
        DocumentSerialNumber = documentSerialNumber;
        MinWidth = InitialWidth;
        MinHeight = InitialHeight;
        SetResourceReference(BackgroundProperty, "SurfacePageBrush");
        SetResourceReference(ForegroundProperty, "TextPrimaryBrush");
        SkinManager.Attach(this);
        if (documentSerialNumber != 0)
            Loaded += OnFirstLoaded;
    }

    protected ToolPanel() : this(0)
    {
    }

    /// <summary>Runtime serial number of the document Rhino created this panel for (0 off-screen).</summary>
    public uint DocumentSerialNumber { get; }

    /// <summary>The panel's document, falling back to the active document.</summary>
    public RhinoDoc? Document => (DocumentSerialNumber != 0 ? RhinoDoc.FromRuntimeSerialNumber(DocumentSerialNumber) : null) ?? RhinoDoc.ActiveDoc;

    /// <summary>Minimum width Rhino gives the dock bar on first open. Override per tool if it needs more.</summary>
    protected virtual double InitialWidth => DefaultInitialWidth;

    /// <summary>Minimum height Rhino gives the dock bar when floating.</summary>
    protected virtual double InitialHeight => DefaultInitialHeight;

    /// <summary>Settings key recording that this panel type has been sized once.</summary>
    public static string SizedKey(Type panelType) => "panel_sized_" + panelType.GUID.ToString("N");

    /// <summary>
    /// The first time a panel type is ever shown, widen its dock bar to <see cref="InitialWidth"/> (see
    /// <see cref="DockBarSizer"/>). After that Rhino's remembered placement and size win, so a user who narrows the
    /// panel keeps it narrow.
    /// </summary>
    private void OnFirstLoaded(object sender, RoutedEventArgs e)
    {
        Loaded -= OnFirstLoaded;
        var plugIn = RhinoGuirePlugIn.Instance;
        if (plugIn is null) return;
        string key = SizedKey(GetType());
        if (plugIn.Store.GetString(key) != null) return;

        Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.ApplicationIdle, new Action(() =>
        {
            string report = EnsureInitialSize();
            plugIn.Store.SetString(key, "1");
            RhinoApp.WriteLine($"RhinoGuire: first open of {GetType().Name}: {report}");
        }));
    }

    /// <summary>Sizes the dock bar to at least <see cref="InitialWidth"/> × <see cref="InitialHeight"/>; returns a report.</summary>
    public string EnsureInitialSize()
    {
        // Rhino 8 floats a new panel in an Eto WPF window (EtoFormWindow, 200 x 200 DIP): widen that window,
        // keeping the chrome around the panel (tab strip, borders).
        var window = Window.GetWindow(this);
        if (window != null && window.IsVisible && ActualWidth > 0)
        {
            double chromeW = Math.Max(0, window.ActualWidth - ActualWidth);
            double chromeH = Math.Max(0, window.ActualHeight - ActualHeight);
            double w = Math.Max(window.ActualWidth, InitialWidth + chromeW);
            double h = Math.Max(window.ActualHeight, InitialHeight + chromeH);
            if (w > window.ActualWidth + 0.5 || h > window.ActualHeight + 0.5)
            {
                string before = $"{window.ActualWidth:0}x{window.ActualHeight:0}";
                window.Width = w;
                window.Height = h;
                return $"floating window {before} -> {w:0}x{h:0} DIP";
            }
            return $"floating window {window.ActualWidth:0}x{window.ActualHeight:0} DIP, large enough";
        }

        var dpi = System.Windows.Media.VisualTreeHelper.GetDpi(this);
        return DockBarSizer.EnsureSize(GetType().GUID,
            (int)Math.Ceiling(InitialWidth * dpi.DpiScaleX), (int)Math.Ceiling(InitialHeight * dpi.DpiScaleY));
    }
}
