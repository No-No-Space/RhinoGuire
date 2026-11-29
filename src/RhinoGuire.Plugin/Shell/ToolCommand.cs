using Rhino;
using Rhino.Commands;
using Rhino.UI;

namespace RhinoGuire.Plugin.Shell;

/// <summary>
/// A tool's command: toggles the tool's dockable panel. Running it when the panel is the visible tab closes the
/// panel; otherwise it opens the panel (or brings its tab to the front).
/// </summary>
/// <typeparam name="TPanel">The tool's panel; it must carry <c>[Guid]</c> and <see cref="ToolPanelAttribute"/>.</typeparam>
public abstract class ToolCommand<TPanel> : Command where TPanel : ToolPanel
{
    /// <summary>The panel's id (its <c>[Guid]</c>).</summary>
    public static Guid PanelId => typeof(TPanel).GUID;

    protected override Result RunCommand(RhinoDoc doc, RunMode mode)
    {
        if (Panels.IsPanelVisible(PanelId, true))
        {
            Panels.ClosePanel(PanelId);
            RhinoApp.WriteLine($"{EnglishName}: panel closed.");
        }
        else
        {
            Panels.OpenPanel(PanelId, true);
            RhinoApp.WriteLine($"{EnglishName}: panel opened.");
        }
        return Result.Success;
    }

    /// <summary>The open panel instance for <paramref name="doc"/>, or null.</summary>
    public static TPanel? OpenInstance(RhinoDoc doc) => Panels.GetPanel<TPanel>(doc);
}
