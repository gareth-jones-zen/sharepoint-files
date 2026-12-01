using System.Globalization;
using PyCompat;

namespace SharePointFiles;

/// <summary>A month a file is for, and every month it covers: a combined "Jan/Feb 2026" deck is filed under one month
/// (the last, by default) and covers both.</summary>
public sealed record Period(int Year, int Month, IReadOnlyList<(int Year, int Month)> Covers)
{
    public string Key => $"{Year:0000}-{Month:00}";

    public string CoversText => string.Join(", ", Covers.Select(c => $"{c.Year:0000}-{c.Month:00}"));

    public static Period Single(int year, int month) => new(year, month, [(year, month)]);

    /// <summary>"2026-11" as a period, or null.</summary>
    public static Period? Parse(string? key)
    {
        if (key is null || key.Length != 7 || key[4] != '-'
            || !int.TryParse(key[..4], NumberStyles.None, CultureInfo.InvariantCulture, out var y)
            || !int.TryParse(key[5..], NumberStyles.None, CultureInfo.InvariantCulture, out var m) || m is < 1 or > 12)
            return null;
        return Single(y, m);
    }

    public static string KeyOf(int year, int month) => $"{year:0000}-{month:00}";

    /// <summary>The month before, as a key.</summary>
    public static string Before(string key, int months)
    {
        var p = Parse(key) ?? throw new FormatException($"'{key}' isn't a month (YYYY-MM).");
        var d = new DateOnly(p.Year, p.Month, 1).AddMonths(-months);
        return KeyOf(d.Year, d.Month);
    }
}

/// <summary>Reads a period from text (a deck's first slide, or a file's name) with a settings pattern whose named
/// groups are month, an optional month2 (the end of a combined "Jan/Feb"), and year.</summary>
public static class Periods
{
    private static readonly string[] Names = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"];

    /// <summary>A month's name or number: "Nov", "November", "Sept", "11". 0 when it isn't one.</summary>
    public static int Month(string text)
    {
        text = text.Trim();
        if (int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out var n))
            return n is >= 1 and <= 12 ? n : 0;
        if (text.Length < 3)
            return 0;
        var i = Array.IndexOf(Names, text[..3].ToLowerInvariant());
        return i < 0 ? 0 : i + 1;
    }

    /// <summary>The period in the text, or null when the pattern doesn't match or the groups aren't a month and year.
    /// combined: "last" files "Jan/Feb 2026" under 2026-02, "first" under 2026-01; both cover both. A two-digit year
    /// is 20xx. Across a year end ("Dec/Jan 2026"), the year belongs to the later month.</summary>
    public static Period? Read(string text, string pattern, string combined = "last")
    {
        var match = PyRegex.Get(pattern).Search(text);
        if (match is null)
            return null;
        var month = match.Groups["month"] is { Success: true } g ? Month(g.Value) : 0;
        var yearText = match.Groups["year"] is { Success: true } y ? y.Value : "";
        if (month == 0 || !int.TryParse(yearText, NumberStyles.None, CultureInfo.InvariantCulture, out var year))
            return null;
        if (yearText.Length == 2)
            year += 2000;
        if (year is < 1990 or > 2200)
            return null;
        var month2 = match.Groups["month2"] is { Success: true } g2 ? Month(g2.Value) : 0;
        if (month2 == 0 || month2 == month)
            return Period.Single(year, month);
        // The year names the later month; an earlier month across a year end is the year before.
        var startYear = month2 < month ? year - 1 : year;
        var covers = new List<(int, int)>();
        for (var d = new DateOnly(startYear, month, 1); d <= new DateOnly(year, month2, 1); d = d.AddMonths(1))
            covers.Add((d.Year, d.Month));
        var (py, pm) = combined == "first" ? covers[0] : covers[^1];
        return new Period(py, pm, covers);
    }
}
