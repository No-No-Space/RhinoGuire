using RhinoGuire.Core.Terrain;

namespace RhinoGuire.Core.Tests.Terrain;

public class LastGradeServiceTests
{
    [Fact]
    public void Starts_empty_and_raises_changed()
    {
        var svc = new LastGradeService();
        Assert.False(svc.HasResult);
        Assert.Empty(svc.StationsOrComputed());

        int changes = 0;
        svc.Changed += (_, _) => changes++;
        var grade = new GradeResult(0, 0, 1, 2, 2, "corridor");
        grade.Stations.Add(new StationArea(0, 1, 0));
        grade.Stations.Add(new StationArea(10, 3, 2));
        svc.Set(new LastGrade(grade, "corridor", "m", null, null, Guid.NewGuid(), Guid.Empty));

        Assert.True(svc.HasResult);
        Assert.Equal("corridor", svc.Current!.Kind);
        Assert.Equal(1, changes);

        // No stored stations: computed from the grade (Python: data.get("stations") or per_station(grade)).
        var st = svc.StationsOrComputed();
        Assert.Equal(2, st.Count);
        Assert.Equal(20.0, st[1].CumCut, 9);

        svc.Clear();
        Assert.False(svc.HasResult);
        Assert.Equal(2, changes);
    }
}
