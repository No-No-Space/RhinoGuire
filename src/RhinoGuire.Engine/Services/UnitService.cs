using Rhino;

namespace RhinoGuire.Engine.Services;

/// <summary>Model unit labels.</summary>
public static class UnitService
{
    /// <summary>
    /// Port of TerrainTools <c>terrain.model_unit_label</c>: the abbreviated model-unit name
    /// ("m", "mm", "ft" …), empty on failure.
    /// </summary>
    public static string ModelUnitLabel(RhinoDoc? doc)
    {
        try
        {
            return doc?.GetUnitSystemName(false, false, true, true) ?? string.Empty;
        }
        catch (Exception)
        {
            return string.Empty;
        }
    }

    /// <summary>
    /// Port of Lindero <c>unit_label</c>: the squared-unit label for the model unit system
    /// ("m²" …), "units²" for systems Lindero does not name.
    /// </summary>
    public static string AreaUnitLabel(RhinoDoc doc) => AreaUnitLabel(doc.ModelUnitSystem);

    /// <inheritdoc cref="AreaUnitLabel(RhinoDoc)"/>
    public static string AreaUnitLabel(UnitSystem system) => system switch
    {
        UnitSystem.Millimeters => "mm²",
        UnitSystem.Centimeters => "cm²",
        UnitSystem.Meters => "m²",
        UnitSystem.Kilometers => "km²",
        UnitSystem.Feet => "ft²",
        UnitSystem.Inches => "in²",
        _ => "units²",
    };
}
