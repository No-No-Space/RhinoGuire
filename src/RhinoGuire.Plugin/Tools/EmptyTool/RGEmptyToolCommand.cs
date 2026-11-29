#if DEBUG
using RhinoGuire.Plugin.Shell;

namespace RhinoGuire.Plugin.Tools.EmptyTool;

/// <summary>Debug-only: toggles the empty tool panel (WP-1C round trip).</summary>
public class RGEmptyToolCommand : ToolCommand<EmptyToolPanel>
{
    public override string EnglishName => "RGEmptyTool";
}
#endif
