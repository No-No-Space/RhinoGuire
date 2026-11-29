using Rhino;

namespace RhinoGuire.Engine.Services;

/// <summary>
/// One undo step around a block of document changes (Trocha: "one undo record per action";
/// Pregonero: "each tagging session is a single Undo step").
/// </summary>
/// <example><code>
/// using (new UndoRecord(doc, "Trocha: update roads"))
/// {
///     // add / replace objects
/// }
/// </code></example>
/// <remarks>
/// Inside a running command Rhino already records undo for the command; an explicit record matters for
/// work started from a panel button, which runs outside any command. Nested records are not started
/// (Rhino ignores <c>BeginUndoRecord</c> while one is active), so an inner scope is a no-op.
/// </remarks>
public sealed class UndoRecord : IDisposable
{
    private readonly RhinoDoc _doc;
    private readonly uint _serial;
    private bool _disposed;

    public UndoRecord(RhinoDoc doc, string description)
    {
        _doc = doc ?? throw new ArgumentNullException(nameof(doc));
        _serial = doc.UndoRecordingIsActive ? 0 : doc.BeginUndoRecord(description);
    }

    /// <summary>True when this scope opened the record (false when nested or recording was off).</summary>
    public bool IsRecording => _serial != 0;

    public void Dispose()
    {
        if (_disposed) return;
        _disposed = true;
        if (_serial != 0)
            _doc.EndUndoRecord(_serial);
    }
}
