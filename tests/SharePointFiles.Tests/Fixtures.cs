using System.IO.Compression;
using System.Net;
using System.Text;
using M365Graph;

namespace SharePointFiles.Tests;

/// <summary>Small made-up decks, built as Open XML in a zip: just the parts the converter reads.</summary>
public sealed class PptxBuilder
{
    private const string Ns =
        "xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" "
        + "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";

    private const string RelNs = "http://schemas.openxmlformats.org/package/2006/relationships";
    private const string RelBase = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";

    private readonly List<(string Shapes, string? Notes, bool Hidden, string? Chart)> slides = [];

    /// <summary>A slide: its shapes' XML, and optionally notes, hidden, and a chart part (rId9).</summary>
    public PptxBuilder Slide(string shapes, string? notes = null, bool hidden = false, string? chart = null)
    {
        slides.Add((shapes, notes, hidden, chart));
        return this;
    }

    public static string Title(string text, long y = 100) =>
        $"<p:sp><p:nvSpPr><p:cNvPr id=\"2\" name=\"Title\"/><p:cNvSpPr/><p:nvPr><p:ph type=\"title\"/></p:nvPr></p:nvSpPr>"
        + $"<p:spPr><a:xfrm><a:off x=\"100\" y=\"{y}\"/><a:ext cx=\"8000\" cy=\"500\"/></a:xfrm></p:spPr>{Body(text)}</p:sp>";

    /// <summary>A title placeholder with no position of its own: it sits where the layout puts it.</summary>
    public static string LayoutTitle(string text) =>
        $"<p:sp><p:nvSpPr><p:cNvPr id=\"2\" name=\"Title\"/><p:cNvSpPr/><p:nvPr><p:ph type=\"ctrTitle\"/></p:nvPr></p:nvSpPr><p:spPr/>{Body(text)}</p:sp>";

    public static string Text(long x, long y, params string[] paragraphs) =>
        $"<p:sp><p:nvSpPr><p:cNvPr id=\"3\" name=\"Text\"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>"
        + $"<p:spPr><a:xfrm><a:off x=\"{x}\" y=\"{y}\"/><a:ext cx=\"4000\" cy=\"500\"/></a:xfrm></p:spPr>{Body(paragraphs)}</p:sp>";

    /// <summary>A placeholder body (idx 1) with no position: the layout's.</summary>
    public static string LayoutBody(params string[] paragraphs) =>
        $"<p:sp><p:nvSpPr><p:cNvPr id=\"4\" name=\"Body\"/><p:cNvSpPr/><p:nvPr><p:ph idx=\"1\"/></p:nvPr></p:nvSpPr><p:spPr/>{Body(paragraphs)}</p:sp>";

    public static string SlideNumber() =>
        "<p:sp><p:nvSpPr><p:cNvPr id=\"9\" name=\"Num\"/><p:cNvSpPr/><p:nvPr><p:ph type=\"sldNum\"/></p:nvPr></p:nvSpPr><p:spPr/>" + Body("7") + "</p:sp>";

    /// <summary>Paragraphs; a leading "&gt;" per level ("&gt;Child") sets a:pPr lvl.</summary>
    public static string Body(params string[] paragraphs)
    {
        var b = new StringBuilder("<p:txBody><a:bodyPr/>");
        foreach (var p in paragraphs)
        {
            var level = p.TakeWhile(c => c == '>').Count();
            var text = WebUtility.HtmlEncode(p[level..]);
            var parts = text.Split("|br|");
            b.Append("<a:p>");
            if (level > 0)
                b.Append($"<a:pPr lvl=\"{level}\"/>");
            for (var i = 0; i < parts.Length; i++)
            {
                if (i > 0)
                    b.Append("<a:br/>");
                b.Append($"<a:r><a:t>{parts[i]}</a:t></a:r>");
            }
            b.Append("</a:p>");
        }
        return b.Append("</p:txBody>").ToString();
    }

    public static string Picture(long x, long y, string alt) =>
        $"<p:pic><p:nvPicPr><p:cNvPr id=\"5\" name=\"Picture\" descr=\"{WebUtility.HtmlEncode(alt)}\"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>"
        + $"<p:blipFill/><p:spPr><a:xfrm><a:off x=\"{x}\" y=\"{y}\"/><a:ext cx=\"100\" cy=\"100\"/></a:xfrm></p:spPr></p:pic>";

    public static string Table(long x, long y, params string[][] rows)
    {
        var b = new StringBuilder($"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id=\"6\" name=\"Table\"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>"
            + $"<p:xfrm><a:off x=\"{x}\" y=\"{y}\"/><a:ext cx=\"100\" cy=\"100\"/></p:xfrm><a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/table\"><a:tbl>");
        foreach (var row in rows)
        {
            b.Append("<a:tr h=\"1\">");
            foreach (var cell in row)
                b.Append(cell == "\u0000" ? "<a:tc hMerge=\"1\"><a:txBody><a:bodyPr/><a:p/></a:txBody></a:tc>"
                    : $"<a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:t>{WebUtility.HtmlEncode(cell)}</a:t></a:r></a:p></a:txBody></a:tc>");
            b.Append("</a:tr>");
        }
        return b.Append("</a:tbl></a:graphicData></a:graphic></p:graphicFrame>").ToString();
    }

    public static string ChartFrame(long x, long y) =>
        $"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id=\"7\" name=\"Chart\"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>"
        + $"<p:xfrm><a:off x=\"{x}\" y=\"{y}\"/><a:ext cx=\"100\" cy=\"100\"/></p:xfrm><a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\">"
        + "<c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" r:id=\"rId9\"/></a:graphicData></a:graphic></p:graphicFrame>";

    /// <summary>A bar chart part: a title, categories and two series of cached values.</summary>
    public static string BarChart(string title, string[] categories, params (string Name, double[] Values)[] series)
    {
        string Str(IEnumerable<string> values) => string.Concat(values.Select((v, i) => $"<c:pt idx=\"{i}\"><c:v>{WebUtility.HtmlEncode(v)}</c:v></c:pt>"));
        var b = new StringBuilder("<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><c:chart>");
        b.Append($"<c:title><c:tx><c:rich><a:p><a:r><a:t>{WebUtility.HtmlEncode(title)}</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:barChart>");
        foreach (var (name, values) in series)
            b.Append($"<c:ser><c:tx><c:strRef><c:strCache><c:pt idx=\"0\"><c:v>{name}</c:v></c:pt></c:strCache></c:strRef></c:tx>"
                     + $"<c:cat><c:strRef><c:strCache>{Str(categories)}</c:strCache></c:strRef></c:cat>"
                     + $"<c:val><c:numRef><c:numCache>{Str(values.Select(v => v.ToString(System.Globalization.CultureInfo.InvariantCulture)))}</c:numCache></c:numRef></c:val></c:ser>");
        return b.Append("</c:barChart></c:plotArea></c:chart></c:chartSpace>").ToString();
    }

    public static string Group(long offX, long offY, string inner) =>
        $"<p:grpSp><p:nvGrpSpPr><p:cNvPr id=\"8\" name=\"Group\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm>"
        + $"<a:off x=\"{offX}\" y=\"{offY}\"/><a:ext cx=\"1000\" cy=\"1000\"/><a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"1000\" cy=\"1000\"/></a:xfrm></p:grpSpPr>{inner}</p:grpSp>";

    public byte[] Build()
    {
        using var memory = new MemoryStream();
        using (var zip = new ZipArchive(memory, ZipArchiveMode.Create, leaveOpen: true))
        {
            void Add(string path, string text)
            {
                using var w = new StreamWriter(zip.CreateEntry(path).Open(), new UTF8Encoding(false));
                w.Write(text);
            }
            Add("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"/>");
            var ids = string.Concat(slides.Select((_, i) => $"<p:sldId id=\"{256 + i}\" r:id=\"rId{i + 1}\"/>"));
            Add("ppt/presentation.xml", $"<p:presentation {Ns}><p:sldIdLst>{ids}</p:sldIdLst></p:presentation>");
            Add("ppt/_rels/presentation.xml.rels", $"<Relationships xmlns=\"{RelNs}\">"
                + string.Concat(slides.Select((_, i) => $"<Relationship Id=\"rId{i + 1}\" Type=\"{RelBase}slide\" Target=\"slides/slide{i + 1}.xml\"/>"))
                + $"<Relationship Id=\"rId99\" Type=\"{RelBase}slideMaster\" Target=\"slideMasters/slideMaster1.xml\"/></Relationships>");
            // A layout whose placeholders hold template text that must never appear: only slides are read.
            Add("ppt/slideLayouts/slideLayout1.xml", $"<p:sldLayout {Ns}><p:cSld><p:spTree>"
                + "<p:sp><p:nvSpPr><p:cNvPr id=\"2\" name=\"T\"/><p:cNvSpPr/><p:nvPr><p:ph type=\"ctrTitle\"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x=\"0\" y=\"50\"/><a:ext cx=\"1\" cy=\"1\"/></a:xfrm></p:spPr>" + Body("Click to edit Master title style") + "</p:sp>"
                + "<p:sp><p:nvSpPr><p:cNvPr id=\"3\" name=\"B\"/><p:cNvSpPr/><p:nvPr><p:ph idx=\"1\"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x=\"0\" y=\"5000\"/><a:ext cx=\"1\" cy=\"1\"/></a:xfrm></p:spPr>" + Body("Click to edit Master text styles") + "</p:sp>"
                + "</p:spTree></p:cSld></p:sldLayout>");
            Add("ppt/slideLayouts/_rels/slideLayout1.xml.rels", $"<Relationships xmlns=\"{RelNs}\"><Relationship Id=\"rId1\" Type=\"{RelBase}slideMaster\" Target=\"../slideMasters/slideMaster1.xml\"/></Relationships>");
            Add("ppt/slideMasters/slideMaster1.xml", $"<p:sldMaster {Ns}><p:cSld><p:spTree/></p:cSld></p:sldMaster>");
            for (var i = 0; i < slides.Count; i++)
            {
                var (shapes, notes, hidden, chart) = slides[i];
                var n = i + 1;
                Add($"ppt/slides/slide{n}.xml", $"<p:sld {Ns}{(hidden ? " show=\"0\"" : "")}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{shapes}</p:spTree></p:cSld></p:sld>");
                var rels = new StringBuilder($"<Relationships xmlns=\"{RelNs}\"><Relationship Id=\"rId1\" Type=\"{RelBase}slideLayout\" Target=\"../slideLayouts/slideLayout1.xml\"/>");
                if (notes is not null)
                {
                    rels.Append($"<Relationship Id=\"rId2\" Type=\"{RelBase}notesSlide\" Target=\"../notesSlides/notesSlide{n}.xml\"/>");
                    Add($"ppt/notesSlides/notesSlide{n}.xml", $"<p:notes {Ns}><p:cSld><p:spTree>"
                        + "<p:sp><p:nvSpPr><p:cNvPr id=\"2\" name=\"Img\"/><p:cNvSpPr/><p:nvPr><p:ph type=\"sldImg\"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>"
                        + "<p:sp><p:nvSpPr><p:cNvPr id=\"3\" name=\"Notes\"/><p:cNvSpPr/><p:nvPr><p:ph type=\"body\" idx=\"1\"/></p:nvPr></p:nvSpPr><p:spPr/>"
                        + Body(notes.Split('\n')) + "</p:sp></p:spTree></p:cSld></p:notes>");
                }
                if (chart is not null)
                {
                    rels.Append($"<Relationship Id=\"rId9\" Type=\"{RelBase}chart\" Target=\"../charts/chart{n}.xml\"/>");
                    Add($"ppt/charts/chart{n}.xml", chart);
                }
                rels.Append($"<Relationship Id=\"rId8\" Type=\"{RelBase}hyperlink\" Target=\"https://example.com/\" TargetMode=\"External\"/></Relationships>");
                Add($"ppt/slides/_rels/slide{n}.xml.rels", rels.ToString());
            }
        }
        return memory.ToArray();
    }

    /// <summary>A two-slide deck whose title slide names a month: enough for the sync tests.</summary>
    public static byte[] Monthly(string titleLine, string body = "All on track") =>
        new PptxBuilder()
            .Slide(Title("Example Ltd Monthly Update") + Text(100, 1000, titleLine))
            .Slide(Title("Summary") + Text(100, 1000, body))
            .Build();
}

/// <summary>Graph in memory: folders by URL, files' bytes by key, and a count of each download.</summary>
public sealed class FakeFiles : IFiles
{
    public Dictionary<string, List<RemoteFile>> Folders { get; } = new(StringComparer.OrdinalIgnoreCase);
    public Dictionary<string, byte[]> Bytes { get; } = [];
    public List<string> Downloads { get; } = [];
    public bool PdfFails { get; set; }
    public Exception? ListFails { get; set; }

    /// <summary>Every download's failure, while set (Graph throttling the content, say).</summary>
    public Exception? ContentFails { get; set; }

    /// <summary>One folder's own failure, by URL (a folder the person can't read, say).</summary>
    public Dictionary<string, Exception> FolderFails { get; } = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>What Explain says, when a test wants other than "refused with the permission held" for a 403.</summary>
    public Func<Exception, PermissionProblem?>? ExplainWith { get; set; }

    public int Resolved { get; private set; }
    private int next;

    public RemoteFile Add(string folderUrl, string name, byte[] bytes, DateTimeOffset modified, string? id = null, string? ctag = null)
    {
        if (!Folders.TryGetValue(folderUrl, out var list))
            Folders[folderUrl] = list = [];
        id ??= $"item{++next}";
        list.RemoveAll(f => f.Id == id);
        var file = new RemoteFile("drive1", id, name, bytes.Length, $"\"e-{id}\"", ctag ?? $"\"c-{id}-{bytes.Length}-{modified.Ticks}\"", modified,
            $"https://example.sharepoint.com/sites/Team/{Uri.EscapeDataString(name)}?web=1");
        list.Add(file);
        Bytes[file.Key] = bytes;
        return file;
    }

    public RemoteFolder Resolve(string url)
    {
        Resolved++;
        if (ListFails is not null)
            throw ListFails;
        if (FolderFails.TryGetValue(url, out var failure))
            throw failure;
        return Folders.ContainsKey(url) ? new RemoteFolder("drive1", url, "folder", url) : throw new GraphRequestException(HttpStatusCode.NotFound, "GET", url, "{\"error\":{\"code\":\"itemNotFound\"}}");
    }

    public IReadOnlyList<RemoteFile> List(RemoteFolder folder) => Folders[folder.Id];

    public byte[] Content(RemoteFile file)
    {
        if (ContentFails is not null)
            throw ContentFails;
        Downloads.Add(file.Name);
        return Bytes[file.Key];
    }

    public byte[] Pdf(RemoteFile file) =>
        PdfFails ? throw new GraphRequestException(HttpStatusCode.NotAcceptable, "GET", "x", "{\"error\":{\"code\":\"notSupported\"}}") : Encoding.ASCII.GetBytes("%PDF-1.7 fake");

    public void SignIn() { }

    public PermissionProblem? Explain(Exception error) => ExplainWith is not null ? ExplainWith(error) :
        error is GraphRequestException { Status: HttpStatusCode.Forbidden } g ? PermissionProblems.Refused(g, "the folder", ["Files.ReadWrite.All"]) : null;
}
