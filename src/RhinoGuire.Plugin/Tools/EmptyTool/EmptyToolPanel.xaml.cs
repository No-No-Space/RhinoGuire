using System.Globalization;
using System.Runtime.InteropServices;
using System.Windows;
using Rhino.Commands;
using Rhino.DocObjects;
using RhinoGuire.Engine.Services;
using RhinoGuire.Plugin.Shell;
using RhinoGuire.UI.Controls;

namespace RhinoGuire.Plugin.Tools.EmptyTool;

/// <summary>
/// WP-1C developer tool: the empty-tool round trip (command → docked panel → pick → status line).
/// </summary>
[Guid("5b0f1c38-7c55-4d0e-9f4e-3c1f0f6a2e71")]
[ToolPanel("RhinoGuire Empty Tool", IconKind.Crosshair, DebugOnly = true)]
public partial class EmptyToolPanel : ToolPanel
{
    /// <summary>The instance docked in Rhino, for scripted checks (off-screen instances never set it).</summary>
    public static EmptyToolPanel? Current { get; private set; }

    public EmptyToolPanel(uint documentSerialNumber) : base(documentSerialNumber)
    {
        InitializeComponent();
        Loaded += (_, _) => { Current = this; RefreshDocumentText(); };
        Unloaded += (_, _) => { if (ReferenceEquals(Current, this)) Current = null; };
        SizeChanged += (_, e) => SizeText.Text = string.Format(CultureInfo.InvariantCulture,
            "Panel {0:0} × {1:0} DIP", e.NewSize.Width, e.NewSize.Height);
    }

    /// <summary>For off-screen snapshots.</summary>
    public EmptyToolPanel() : this(0)
    {
    }

    /// <summary>The status line, for scripted checks.</summary>
    public StatusLine StatusLine => Status;

    /// <summary>Runs the pick as the button does (a preselected object is taken without prompting).</summary>
    public void Pick() => OnPickClicked(this, new RoutedEventArgs());

    private void OnPickClicked(object sender, RoutedEventArgs e)
    {
        var doc = Document;
        if (doc is null)
        {
            Status.Show(StatusKind.Error, "No active document.");
            return;
        }

        Status.Show(StatusKind.Busy, "Pick an object in a viewport…");
        PickResult pick;
        try
        {
            pick = ObjectPicker.PickOne("Pick an object for the empty tool", ObjectType.AnyObject, preselect: true);
        }
        catch (Exception ex)
        {
            Status.Show(StatusKind.Error, $"Pick failed: {ex.Message}");
            return;
        }

        if (!pick.Ok)
        {
            Status.Show(StatusKind.Warning, pick.Result == Result.Cancel ? "Pick cancelled." : $"Pick ended: {pick.Result}.");
            return;
        }

        var obj = pick.First!.Object();
        string type = obj?.Geometry?.GetType().Name ?? "object";
        string layer = obj != null && obj.Attributes.LayerIndex >= 0 ? doc.Layers[obj.Attributes.LayerIndex].FullPath : "?";
        int keys = UserTextService.Keys(obj).Count;
        Status.Show(StatusKind.Success, $"{type} on {layer}, {keys} user text key{(keys == 1 ? "" : "s")}. Id {pick.First.ObjectId}.");
        RefreshDocumentText();
    }

    private void RefreshDocumentText()
    {
        var doc = Document;
        if (doc is null)
        {
            DocumentText.Text = "No document.";
            return;
        }
        string unit = UnitService.ModelUnitLabel(doc);
        DocumentText.Text = string.Format(CultureInfo.InvariantCulture, "{0} · unit {1} · {2} layers · {3} user text keys",
            string.IsNullOrEmpty(doc.Name) ? "Untitled" : doc.Name, unit.Length > 0 ? unit : "—",
            LayerService.FullPaths(doc).Count, UserTextService.AllKeys(doc).Count);
    }
}
