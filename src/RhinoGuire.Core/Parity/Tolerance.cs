using System.Globalization;
using System.Text.RegularExpressions;

namespace RhinoGuire.Core.Parity;

/// <summary>How a value is compared against its golden counterpart.</summary>
public enum ToleranceKind
{
    /// <summary>Must be equal (numbers bit-for-bit, strings ordinal).</summary>
    Exact,
    /// <summary>|actual − expected| ≤ value · max(|expected|, |actual|), with a 1e-12 absolute floor for zeros.</summary>
    Relative,
    /// <summary>|actual − expected| ≤ value.</summary>
    Absolute,
    /// <summary>Not compared (values that legitimately differ between runs, e.g. GUIDs of new objects).</summary>
    Ignore,
}

/// <summary>A comparison rule for one value. Strings, booleans and nulls are always compared exactly.</summary>
public readonly record struct Tolerance(ToleranceKind Kind, double Value)
{
    /// <summary>Absolute floor of <see cref="ToleranceKind.Relative"/>, so 0 vs 1e-15 passes.</summary>
    public const double RelativeFloor = 1e-12;

    public static Tolerance Exact { get; } = new(ToleranceKind.Exact, 0);

    public static Tolerance Ignore { get; } = new(ToleranceKind.Ignore, 0);

    public static Tolerance Relative(double value) => new(ToleranceKind.Relative, value);

    public static Tolerance Absolute(double value) => new(ToleranceKind.Absolute, value);

    /// <summary>PLAN.md Verification: areas and volumes within 1e-6 relative.</summary>
    public static Tolerance AreaVolume { get; } = Relative(1e-6);

    /// <summary>True when <paramref name="actual"/> is close enough to <paramref name="expected"/>.</summary>
    public bool Accepts(double expected, double actual)
    {
        if (Kind == ToleranceKind.Ignore) return true;
        if (double.IsNaN(expected) || double.IsNaN(actual)) return double.IsNaN(expected) && double.IsNaN(actual);
        if (double.IsInfinity(expected) || double.IsInfinity(actual)) return expected.Equals(actual);
        double diff = Math.Abs(actual - expected);
        return Kind switch
        {
            ToleranceKind.Exact => expected.Equals(actual),
            ToleranceKind.Absolute => diff <= Value,
            _ => diff <= Value * Math.Max(Math.Abs(expected), Math.Abs(actual)) || diff <= RelativeFloor,
        };
    }

    public override string ToString() => Kind switch
    {
        ToleranceKind.Exact => "exact",
        ToleranceKind.Ignore => "ignored",
        ToleranceKind.Absolute => "abs " + Value.ToString("G6", CultureInfo.InvariantCulture),
        _ => "rel " + Value.ToString("G6", CultureInfo.InvariantCulture),
    };
}

/// <summary>
/// Tolerances by value path. Paths look like <c>s3.levels.Level 01.total</c> or
/// <c>objects[2].area</c>; patterns use <c>*</c> for any run of characters within one
/// dot-separated segment and <c>**</c> for anything (including dots). The first matching
/// rule wins; numbers without a rule use <see cref="DefaultNumber"/>.
/// </summary>
public sealed class ToleranceRules
{
    private readonly List<(string Pattern, Regex Regex, Tolerance Tolerance)> _rules = new();

    /// <summary>Tolerance for numbers no rule matches (PLAN.md: 1e-6 relative).</summary>
    public Tolerance DefaultNumber { get; set; } = Tolerance.AreaVolume;

    /// <summary>Adds a rule; earlier rules take precedence.</summary>
    public ToleranceRules Add(string pattern, Tolerance tolerance)
    {
        _rules.Add((pattern, ToRegex(pattern), tolerance));
        return this;
    }

    /// <summary>The rule for <paramref name="path"/>, or null when none matches.</summary>
    public Tolerance? Match(string path)
    {
        foreach (var (_, regex, tol) in _rules)
            if (regex.IsMatch(path))
                return tol;
        return null;
    }

    /// <summary>The tolerance for a number at <paramref name="path"/>.</summary>
    public Tolerance ForNumber(string path) => Match(path) ?? DefaultNumber;

    /// <summary>True when the path is excluded from comparison.</summary>
    public bool IsIgnored(string path) => Match(path) is { Kind: ToleranceKind.Ignore };

    internal static Regex ToRegex(string pattern)
    {
        string escaped = Regex.Escape(pattern);
        // Regex.Escape turns * into \*; "**" first, then single "*".
        escaped = escaped.Replace(@"\*\*", "\u0001").Replace(@"\*", "[^.]*").Replace("\u0001", ".*");
        return new Regex("^" + escaped + "$", RegexOptions.CultureInvariant);
    }
}
