namespace RhinoGuire.Core.Terrain;

/// <summary>
/// The last grading a terrain tool produced: what PadGrader and WayGrader put in
/// <c>sc.sticky["terraintools_last_grade"]</c> for CutFillReport's "from last grading" mode.
/// </summary>
/// <param name="Grade">The heightfield.</param>
/// <param name="Kind">"pad" or "corridor".</param>
/// <param name="Unit">Model unit label at the time (e.g. "m"), may be empty.</param>
/// <param name="Kpi">Cut/fill summary computed by the grader.</param>
/// <param name="Stations">Per-station volumes (corridors), null for pads.</param>
/// <param name="TerrainId">The terrain object graded against.</param>
/// <param name="MeshId">The graded mesh added to the document (Guid.Empty if none).</param>
public sealed record LastGrade(
    GradeResult Grade,
    string Kind,
    string Unit,
    CutFillSummary? Kpi,
    IReadOnlyList<StationVolume>? Stations,
    Guid TerrainId,
    Guid MeshId);

/// <summary>
/// In-memory replacement for <c>sc.sticky["terraintools_last_grade"]</c>: lives for the Rhino
/// session, like the sticky dictionary, and is not saved with the document.
/// </summary>
public sealed class LastGradeService
{
    private LastGrade? _current;

    /// <summary>The last grading, or null when no grader has run in this session.</summary>
    public LastGrade? Current => _current;

    /// <summary>True when a grading is available.</summary>
    public bool HasResult => _current != null;

    /// <summary>Raised after <see cref="Set"/> or <see cref="Clear"/>.</summary>
    public event EventHandler? Changed;

    /// <summary>Replaces the stored grading (Python: <c>sc.sticky[...] = {...}</c>).</summary>
    public void Set(LastGrade grade)
    {
        _current = grade ?? throw new ArgumentNullException(nameof(grade));
        Changed?.Invoke(this, EventArgs.Empty);
    }

    /// <summary>Forgets the stored grading.</summary>
    public void Clear()
    {
        _current = null;
        Changed?.Invoke(this, EventArgs.Empty);
    }

    /// <summary>
    /// The stations CutFillReport uses: the stored ones, else computed from the grade
    /// (Python: <c>data.get("stations") or _volumes.per_station(grade)</c>).
    /// </summary>
    public IReadOnlyList<StationVolume> StationsOrComputed()
    {
        var c = _current;
        if (c is null) return Array.Empty<StationVolume>();
        if (c.Stations is { Count: > 0 }) return c.Stations;
        return Volumes.PerStation(c.Grade);
    }
}
