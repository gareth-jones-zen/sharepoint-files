using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace SharePointFiles;

/// <summary>A PPTX that can't be read: not a zip, no presentation part, or XML that isn't well formed.</summary>
public sealed class DeckException(string message, Exception? inner = null) : Exception(message, inner);

/// <summary>One thing on a slide, in reading order: a text frame's paragraphs, a table, a chart, a picture.</summary>
public sealed record SlideBlock(string Kind, IReadOnlyList<string> Lines, bool HasText);

/// <summary>One slide as read: its number (1-based, in the presentation's order), whether it's hidden, its title,
/// what's on it in reading order, and its speaker notes.</summary>
public sealed record Slide(int Number, bool Hidden, string? Title, IReadOnlyList<SlideBlock> Blocks, IReadOnlyList<string> Notes)
{
    /// <summary>Whether anything on it (besides the title) is text a reader can use.</summary>
    public bool HasText => Blocks.Any(b => b.HasText);

    /// <summary>The slide's text, title first, one paragraph a line: what a period is read from.</summary>
    public string PlainText =>
        string.Join("\n", (Title is null ? [] : new[] { Title }).Concat(Blocks.Where(b => b.Kind == "text").SelectMany(b => b.Lines)
            .Select(l => l.TrimStart(' ', '-'))));
}

/// <summary>A PowerPoint deck read from its Open XML: the slides (never the layouts or masters, whose placeholder text
/// such as "Click to edit Master title style" isn't the deck's), in the presentation's order. No Office, no Open XML
/// SDK: the zip and the slide XML are read directly, so it runs under Native AOT.</summary>
public sealed class Deck
{
    private static readonly XNamespace P = "http://schemas.openxmlformats.org/presentationml/2006/main";
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    private static readonly XNamespace Dgm = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
    private static readonly XNamespace Rel = "http://schemas.openxmlformats.org/package/2006/relationships";
    private static readonly XNamespace Mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";

    private const string TableUri = "http://schemas.openxmlformats.org/drawingml/2006/table";
    private const string ChartUri = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    private const string DiagramUri = "http://schemas.openxmlformats.org/drawingml/2006/diagram";

    public IReadOnlyList<Slide> Slides { get; }

    private Deck(IReadOnlyList<Slide> slides) => Slides = slides;

    public static Deck Read(string path)
    {
        using var stream = File.OpenRead(path);
        return Read(stream);
    }

    public static Deck Read(byte[] bytes)
    {
        using var stream = new MemoryStream(bytes, writable: false);
        return Read(stream);
    }

    public static Deck Read(Stream stream)
    {
        try
        {
            using var zip = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
            var package = new Package(zip);
            var presentation = package.Xml("ppt/presentation.xml") ?? throw new DeckException("Not a PowerPoint deck: it has no ppt/presentation.xml.");
            var rels = package.Rels("ppt/presentation.xml");
            var slides = new List<Slide>();
            var number = 0;
            foreach (var id in presentation.Root!.Element(P + "sldIdLst")?.Elements(P + "sldId") ?? [])
            {
                var rid = (string?)id.Attribute(R + "id");
                if (rid is null || !rels.TryGetValue(rid, out var target))
                    continue;
                number++;
                slides.Add(ReadSlide(package, target.Path, number));
            }
            return new Deck(slides);
        }
        catch (InvalidDataException error)
        {
            throw new DeckException($"Not a PowerPoint deck (not a zip file): {error.Message}", error);
        }
        catch (XmlException error)
        {
            throw new DeckException($"The deck's XML can't be read: {error.Message}", error);
        }
    }

    // ---- a slide ----

    private sealed record Positioned(long Y, long X, int Order, SlideBlock Block);

    private static Slide ReadSlide(Package package, string path, int number)
    {
        var xml = package.Xml(path) ?? throw new DeckException($"The deck names a slide that isn't there ({path}).");
        var root = xml.Root!;
        var hidden = (string?)root.Attribute("show") is "0" or "false";
        var rels = package.Rels(path);
        var layout = rels.Values.FirstOrDefault(r => r.Type.EndsWith("/slideLayout", StringComparison.Ordinal));
        var places = new Placeholders(package, layout?.Path);

        string? title = null;
        var items = new List<Positioned>();
        var order = 0;
        var tree = root.Element(P + "cSld")?.Element(P + "spTree");
        if (tree is not null)
            Walk(tree, Transform.Identity);

        void Walk(XElement parent, Transform transform)
        {
            foreach (var shape in Expand(parent.Elements()))
            {
                var name = shape.Name;
                if (name == P + "sp")
                {
                    var ph = shape.Element(P + "nvSpPr")?.Element(P + "nvPr")?.Element(P + "ph");
                    var type = ph is null ? null : (string?)ph.Attribute("type") ?? "body";
                    if (type is "sldNum" or "dt" or "ftr" or "hdr")
                        continue;
                    var paragraphs = Paragraphs(shape.Element(P + "txBody"));
                    if (type is "title" or "ctrTitle")
                    {
                        var text = string.Join(" ", paragraphs.Select(p => p.Text).Where(t => t.Length > 0));
                        if (title is null && text.Length > 0)
                        {
                            title = text;
                            continue;
                        }
                    }
                    if (paragraphs.All(p => p.Text.Length == 0))
                        continue;
                    var (x, y) = transform.Apply(Offset(shape.Element(P + "spPr")) ?? places.Find(ph) ?? (0, 0));
                    items.Add(new Positioned(y, x, order++, TextBlock(paragraphs)));
                }
                else if (name == P + "grpSp")
                {
                    Walk(shape, transform.Then(shape.Element(P + "grpSpPr")?.Element(A + "xfrm")));
                }
                else if (name == P + "graphicFrame")
                {
                    var (x, y) = transform.Apply(Offset(shape) ?? (0, 0));
                    var data = shape.Element(A + "graphic")?.Element(A + "graphicData");
                    var uri = (string?)data?.Attribute("uri");
                    SlideBlock? block = uri switch
                    {
                        TableUri => Table(data!.Element(A + "tbl")),
                        ChartUri => Chart(package, rels, data!.Element(C + "chart")),
                        DiagramUri => Diagram(package, rels, data!.Element(Dgm + "relIds")),
                        _ => new SlideBlock("object", [$"[embedded object{AltText(shape.Element(P + "nvGraphicFramePr"))}]"], false),
                    };
                    if (block is not null)
                        items.Add(new Positioned(y, x, order++, block));
                }
                else if (name == P + "pic")
                {
                    var (x, y) = transform.Apply(Offset(shape.Element(P + "spPr")) ?? (0, 0));
                    items.Add(new Positioned(y, x, order++, new SlideBlock("image", [$"[image{AltText(shape.Element(P + "nvPicPr"))}]"], false)));
                }
            }
        }

        var blocks = items.OrderBy(i => i.Y).ThenBy(i => i.X).ThenBy(i => i.Order).Select(i => i.Block).ToList();
        var notes = rels.Values.FirstOrDefault(r => r.Type.EndsWith("/notesSlide", StringComparison.Ordinal)) is { } n ? Notes(package, n.Path) : [];
        return new Slide(number, hidden, title, blocks, notes);
    }

    /// <summary>A shape tree's children, with mc:AlternateContent replaced by its first choice (or its fallback).</summary>
    private static IEnumerable<XElement> Expand(IEnumerable<XElement> elements)
    {
        foreach (var e in elements)
        {
            if (e.Name == Mc + "AlternateContent")
            {
                var pick = e.Element(Mc + "Choice") ?? e.Element(Mc + "Fallback");
                if (pick is not null)
                    foreach (var inner in Expand(pick.Elements()))
                        yield return inner;
            }
            else
                yield return e;
        }
    }

    private static string AltText(XElement? nonVisual)
    {
        var props = nonVisual?.Element(P + "cNvPr");
        var alt = Clean((string?)props?.Attribute("descr") ?? (string?)props?.Attribute("title") ?? "");
        return alt.Length > 0 ? ": " + alt : "";
    }

    /// <summary>The a:off of an element's a:xfrm (or a graphicFrame's p:xfrm), in EMUs.</summary>
    private static (long X, long Y)? Offset(XElement? holder)
    {
        var off = (holder?.Element(A + "xfrm") ?? holder?.Element(P + "xfrm"))?.Element(A + "off");
        return off is null ? null : (Long(off, "x"), Long(off, "y"));
    }

    private static long Long(XElement e, string attribute) =>
        long.TryParse((string?)e.Attribute(attribute), NumberStyles.Integer, CultureInfo.InvariantCulture, out var v) ? v : 0;

    /// <summary>A group's transform: child offsets map from the group's child space (chOff, chExt) to its own (off, ext).</summary>
    private sealed record Transform(double Sx, double Sy, double Dx, double Dy)
    {
        public static Transform Identity { get; } = new(1, 1, 0, 0);

        public (long X, long Y) Apply((long X, long Y) p) => ((long)(p.X * Sx + Dx), (long)(p.Y * Sy + Dy));

        public Transform Then(XElement? xfrm)
        {
            if (xfrm is null)
                return this;
            var off = xfrm.Element(A + "off");
            var ext = xfrm.Element(A + "ext");
            var chOff = xfrm.Element(A + "chOff");
            var chExt = xfrm.Element(A + "chExt");
            if (off is null || chOff is null)
                return this;
            double Ratio(string attr) =>
                ext is not null && chExt is not null && Long(chExt, attr) != 0 ? (double)Long(ext, attr) / Long(chExt, attr) : 1;
            var sx = Ratio("cx");
            var sy = Ratio("cy");
            // inner: child -> group space; then this (outer) transform
            var gx = Long(off, "x") - Long(chOff, "x") * sx;
            var gy = Long(off, "y") - Long(chOff, "y") * sy;
            return new Transform(Sx * sx, Sy * sy, Sx * gx + Dx, Sy * gy + Dy);
        }
    }

    /// <summary>Where a placeholder with no position of its own sits: its layout's (by idx, then type), then the master's.</summary>
    private sealed class Placeholders(Package package, string? layoutPath)
    {
        private List<(string Type, string? Idx, (long, long)? At)>? layout;
        private List<(string Type, string? Idx, (long, long)? At)>? master;

        public (long X, long Y)? Find(XElement? ph)
        {
            if (ph is null || layoutPath is null)
                return null;
            var type = (string?)ph.Attribute("type") ?? "body";
            var idx = (string?)ph.Attribute("idx");
            layout ??= Read(layoutPath);
            var found = Match(layout, type, idx);
            if (found is not null)
                return found;
            if (master is null)
            {
                var m = package.Rels(layoutPath).Values.FirstOrDefault(r => r.Type.EndsWith("/slideMaster", StringComparison.Ordinal));
                master = m is null ? [] : Read(m.Path);
            }
            return Match(master, type, null);
        }

        private static (long, long)? Match(List<(string Type, string? Idx, (long, long)? At)> list, string type, string? idx) =>
            (idx is not null ? list.FirstOrDefault(p => p.Idx == idx && p.At is not null).At : null)
            ?? list.FirstOrDefault(p => Same(p.Type, type) && p.At is not null).At;

        private static bool Same(string a, string b) =>
            a == b || (a is "title" or "ctrTitle" && b is "title" or "ctrTitle") || (a is "body" or "subTitle" or "obj" && b is "body" or "subTitle" or "obj");

        private List<(string, string?, (long, long)?)> Read(string path)
        {
            var list = new List<(string, string?, (long, long)?)>();
            var xml = package.Xml(path);
            foreach (var sp in xml?.Descendants(P + "sp") ?? [])
            {
                var ph = sp.Element(P + "nvSpPr")?.Element(P + "nvPr")?.Element(P + "ph");
                if (ph is not null)
                    list.Add(((string?)ph.Attribute("type") ?? "body", (string?)ph.Attribute("idx"), Offset(sp.Element(P + "spPr"))));
            }
            return list;
        }
    }

    // ---- text ----

    private sealed record Paragraph(int Level, string Text);

    private static List<Paragraph> Paragraphs(XElement? body)
    {
        var list = new List<Paragraph>();
        foreach (var p in body?.Elements(A + "p") ?? [])
        {
            var level = p.Element(A + "pPr") is { } ppr && int.TryParse((string?)ppr.Attribute("lvl"), out var l) ? Math.Clamp(l, 0, 8) : 0;
            list.Add(new Paragraph(level, ParagraphText(p)));
        }
        return list;
    }

    private static string ParagraphText(XElement p)
    {
        var b = new StringBuilder();
        foreach (var e in p.Elements())
        {
            if (e.Name == A + "r" || e.Name == A + "fld")
                b.Append((string?)e.Element(A + "t"));
            else if (e.Name == A + "br")
                b.Append(' ');
        }
        return Clean(b.ToString());
    }

    /// <summary>Whitespace (vertical tabs, non-breaking spaces, runs) as single spaces, trimmed.</summary>
    internal static string Clean(string text) => Regex.Replace(text, @"[\s \u000B]+", " ").Trim();

    private static SlideBlock TextBlock(List<Paragraph> paragraphs)
    {
        var used = paragraphs.Where(p => p.Text.Length > 0).ToList();
        if (used.Count == 1)
            return new SlideBlock("text", [used[0].Text], true);
        var minimum = used.Min(p => p.Level);
        return new SlideBlock("text", used.Select(p => new string(' ', 2 * (p.Level - minimum)) + "- " + p.Text).ToList(), true);
    }

    private static string Cell(string text) => text.Replace("|", "\\|", StringComparison.Ordinal);

    private static SlideBlock? Table(XElement? tbl)
    {
        if (tbl is null)
            return null;
        var rows = new List<List<string>>();
        foreach (var tr in tbl.Elements(A + "tr"))
        {
            var row = new List<string>();
            foreach (var tc in tr.Elements(A + "tc"))
            {
                var merged = (string?)tc.Attribute("hMerge") is "1" or "true" || (string?)tc.Attribute("vMerge") is "1" or "true";
                row.Add(merged ? "" : Cell(string.Join("<br>", Paragraphs(tc.Element(A + "txBody")).Select(p => p.Text).Where(t => t.Length > 0))));
            }
            rows.Add(row);
        }
        if (rows.Count == 0)
            return null;
        var width = Math.Max(1, rows.Max(r => r.Count));
        foreach (var r in rows)
            while (r.Count < width)
                r.Add("");
        var lines = new List<string> { "| " + string.Join(" | ", rows[0]) + " |", "|" + string.Concat(Enumerable.Repeat("---|", width)) };
        lines.AddRange(rows.Skip(1).Select(r => "| " + string.Join(" | ", r) + " |"));
        var hasText = rows.Any(r => r.Any(c => c.Length > 0));
        return new SlideBlock("table", lines, hasText);
    }

    private static SlideBlock? Chart(Package package, Dictionary<string, Relationship> rels, XElement? chartRef)
    {
        var rid = (string?)chartRef?.Attribute(R + "id");
        if (rid is null || !rels.TryGetValue(rid, out var target))
            return new SlideBlock("chart", ["[chart]"], false);
        var chart = package.Xml(target.Path)?.Root?.Element(C + "chart");
        if (chart is null)
            return new SlideBlock("chart", ["[chart]"], false);
        var title = Clean(string.Join(" ", chart.Element(C + "title")?.Descendants(A + "t").Select(t => t.Value) ?? []));
        var series = new List<(string Name, Dictionary<int, string> Values, Dictionary<int, string> Categories)>();
        var kinds = new List<string>();
        foreach (var plot in chart.Element(C + "plotArea")?.Elements().Where(e => e.Name.LocalName.EndsWith("Chart", StringComparison.Ordinal)) ?? [])
        {
            kinds.Add(plot.Name.LocalName[..^"Chart".Length].Replace("3D", " 3D", StringComparison.Ordinal));
            foreach (var ser in plot.Elements(C + "ser"))
            {
                var tx = ser.Element(C + "tx");
                var name = Clean(string.Join(" ", tx?.Descendants(C + "v").Select(v => v.Value) ?? []));
                var values = Points(ser.Element(C + "val") ?? ser.Element(C + "yVal"));
                var cats = Points(ser.Element(C + "cat") ?? ser.Element(C + "xVal"));
                series.Add((name.Length > 0 ? name : $"Series {series.Count + 1}", values, cats));
            }
        }
        var head = $"Chart ({(kinds.Count == 0 ? "unknown" : string.Join(", ", kinds.Distinct()))}){(title.Length > 0 ? ": " + title : "")}";
        if (series.Count == 0 || series.All(s => s.Values.Count == 0))
            return new SlideBlock("chart", [head + " (no data in the file)"], title.Length > 0);
        var categories = series.Select(s => s.Categories).FirstOrDefault(c => c.Count > 0) ?? [];
        var indexes = series.SelectMany(s => s.Values.Keys).Concat(categories.Keys).Distinct().Order().ToList();
        var lines = new List<string>
        {
            head,
            "",
            "| " + string.Join(" | ", new[] { "Category" }.Concat(series.Select(s => Cell(s.Name)))) + " |",
            "|" + string.Concat(Enumerable.Repeat("---|", series.Count + 1)),
        };
        foreach (var i in indexes)
            lines.Add("| " + string.Join(" | ", new[] { Cell(categories.GetValueOrDefault(i, (i + 1).ToString(CultureInfo.InvariantCulture))) }
                .Concat(series.Select(s => Cell(s.Values.GetValueOrDefault(i, ""))))) + " |");
        return new SlideBlock("chart", lines, true);
    }

    /// <summary>A series' cached points by index: c:strCache, c:numCache, or the first level of c:multiLvlStrCache.</summary>
    private static Dictionary<int, string> Points(XElement? holder)
    {
        var points = new Dictionary<int, string>();
        if (holder is null)
            return points;
        var cache = holder.Descendants().FirstOrDefault(e => e.Name == C + "strCache" || e.Name == C + "numCache" || e.Name == C + "strLit" || e.Name == C + "numLit")
                    ?? holder.Descendants(C + "multiLvlStrCache").FirstOrDefault()?.Element(C + "lvl");
        foreach (var pt in cache?.Elements(C + "pt") ?? [])
            if (int.TryParse((string?)pt.Attribute("idx"), out var idx))
                points[idx] = Clean((string?)pt.Element(C + "v") ?? "");
        return points;
    }

    private static SlideBlock? Diagram(Package package, Dictionary<string, Relationship> rels, XElement? relIds)
    {
        var rid = (string?)relIds?.Attribute(R + "dm");
        if (rid is null || !rels.TryGetValue(rid, out var target))
            return new SlideBlock("diagram", ["[diagram]"], false);
        var data = package.Xml(target.Path);
        var lines = new List<string>();
        foreach (var pt in data?.Descendants(Dgm + "pt") ?? [])
        {
            if ((string?)pt.Attribute("type") is "parTrans" or "sibTrans" or "pres" or "doc")
                continue;
            var text = Clean(string.Join(" ", pt.Element(Dgm + "t")?.Elements(A + "p").Select(ParagraphText) ?? []));
            if (text.Length > 0)
                lines.Add("- " + text);
        }
        return lines.Count == 0 ? new SlideBlock("diagram", ["[diagram]"], false) : new SlideBlock("diagram", lines, true);
    }

    private static List<string> Notes(Package package, string path)
    {
        var xml = package.Xml(path);
        var lines = new List<string>();
        foreach (var sp in xml?.Descendants(P + "sp") ?? [])
        {
            var ph = sp.Element(P + "nvSpPr")?.Element(P + "nvPr")?.Element(P + "ph");
            if (ph is null || ((string?)ph.Attribute("type") ?? "body") != "body")
                continue;
            lines.AddRange(Paragraphs(sp.Element(P + "txBody")).Select(p => p.Text).Where(t => t.Length > 0));
        }
        return lines;
    }

    // ---- the package ----

    internal sealed record Relationship(string Type, string Path);

    private sealed class Package(ZipArchive zip)
    {
        private readonly Dictionary<string, XDocument?> xml = new(StringComparer.OrdinalIgnoreCase);

        public XDocument? Xml(string path)
        {
            if (xml.TryGetValue(path, out var doc))
                return doc;
            var entry = zip.GetEntry(path) ?? zip.Entries.FirstOrDefault(e => e.FullName.Equals(path, StringComparison.OrdinalIgnoreCase));
            if (entry is null)
                return xml[path] = null;
            using var stream = entry.Open();
            var settings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null };
            using var reader = XmlReader.Create(stream, settings);
            return xml[path] = XDocument.Load(reader);
        }

        /// <summary>A part's relationships by id, with internal targets made full paths in the package.</summary>
        public Dictionary<string, Relationship> Rels(string part)
        {
            var folder = part.Contains('/') ? part[..part.LastIndexOf('/')] : "";
            var relsPath = (folder.Length > 0 ? folder + "/" : "") + "_rels/" + part[(part.LastIndexOf('/') + 1)..] + ".rels";
            var result = new Dictionary<string, Relationship>(StringComparer.Ordinal);
            foreach (var r in Xml(relsPath)?.Root?.Elements(Rel + "Relationship") ?? [])
            {
                if ((string?)r.Attribute("TargetMode") == "External")
                    continue;
                var id = (string?)r.Attribute("Id");
                var target = (string?)r.Attribute("Target");
                if (id is null || target is null)
                    continue;
                result[id] = new Relationship((string?)r.Attribute("Type") ?? "", Resolve(folder, target));
            }
            return result;
        }

        private static string Resolve(string folder, string target)
        {
            var parts = new List<string>();
            if (!target.StartsWith('/'))
                parts.AddRange(folder.Split('/', StringSplitOptions.RemoveEmptyEntries));
            foreach (var piece in target.Split('/', StringSplitOptions.RemoveEmptyEntries))
            {
                if (piece == "..")
                {
                    if (parts.Count > 0)
                        parts.RemoveAt(parts.Count - 1);
                }
                else if (piece != ".")
                    parts.Add(Uri.UnescapeDataString(piece));
            }
            return string.Join("/", parts);
        }
    }
}

/// <summary>A deck as markdown, slide by slide.</summary>
public static class DeckMarkdown
{
    /// <summary>The body (no frontmatter): "## Slide N: title", what's on it in reading order, then its notes. A slide
    /// with no readable text names its page in the PDF; paragraphs matching a <paramref name="drop"/> pattern (a
    /// classification label on every slide, say) are left out.</summary>
    public static string Write(Deck deck, IReadOnlyList<Func<string, bool>>? drop = null)
    {
        drop ??= [];
        bool Dropped(string line) => drop.Any(d => d(line.TrimStart(' ', '-')));
        var b = new StringBuilder();
        var page = 0;
        foreach (var slide in deck.Slides)
        {
            if (!slide.Hidden)
                page++;
            if (b.Length > 0)
                b.Append('\n');
            b.Append("## Slide ").Append(slide.Number.ToString(CultureInfo.InvariantCulture));
            if (slide.Title is { Length: > 0 } title && !Dropped(title))
                b.Append(": ").Append(title);
            if (slide.Hidden)
                b.Append(" (hidden)");
            b.Append("\n\n");
            var readable = false;
            foreach (var block in slide.Blocks)
            {
                var lines = block.Kind == "text" ? block.Lines.Where(l => !Dropped(l)).ToList() : block.Lines.ToList();
                if (lines.Count == 0)
                    continue;
                if (block.Kind == "text" && lines.All(l => l.StartsWith("  ", StringComparison.Ordinal)))
                    lines = lines.Select(l => l[2..]).ToList();
                foreach (var line in lines)
                    b.Append(block.Kind == "text" ? Escape(line) : line).Append('\n');
                b.Append('\n');
                readable |= block.HasText;
            }
            if (!readable)
            {
                b.Append(slide.Hidden
                    ? "*No readable text on this slide (a picture or embedded object, or empty): see the original deck (hidden slides may not be in the PDF).*\n\n"
                    : $"*No readable text on this slide (a picture or embedded object, or empty): see the PDF, page {page}.*\n\n");
            }
            var notes = slide.Notes.Where(n => !Dropped(n)).ToList();
            if (notes.Count > 0)
            {
                b.Append("Notes:\n\n");
                foreach (var n in notes)
                    b.Append("> ").Append(n).Append('\n');
                b.Append('\n');
            }
        }
        return b.ToString().TrimEnd('\n') + "\n";
    }

    /// <summary>Text that markdown would read as a heading or a quote, escaped (a bullet's own "- " is kept).</summary>
    private static string Escape(string line)
    {
        var indent = line.Length - line.TrimStart(' ').Length;
        var rest = line[indent..];
        var bullet = rest.StartsWith("- ", StringComparison.Ordinal) ? "- " : "";
        var text = rest[bullet.Length..];
        if (text.StartsWith('#') || text.StartsWith('>') || (bullet.Length == 0 && (text.StartsWith("- ", StringComparison.Ordinal) || text.StartsWith("* ", StringComparison.Ordinal) || text.StartsWith("+ ", StringComparison.Ordinal))))
            text = "\\" + text;
        return line[..indent] + bullet + text;
    }
}
