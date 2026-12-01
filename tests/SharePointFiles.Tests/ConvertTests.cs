using static SharePointFiles.Tests.PptxBuilder;

namespace SharePointFiles.Tests;

public class ConvertTests
{
    private static string Markdown(PptxBuilder deck, params string[] drop) =>
        DeckMarkdown.Write(Deck.Read(deck.Build()), drop.Select(d => (Func<string, bool>)(line => PyCompat.PyRegex.Get(d).IsMatch(line))).ToList());

    [Fact]
    public void Titles_text_in_reading_order_and_bullet_levels()
    {
        var md = Markdown(new PptxBuilder().Slide(
            Text(5000, 2000, "Right column") + Text(100, 2000, "Left column") + Title("Progress this month")
            + Text(100, 1000, "Delivery", ">Alpha on track", ">>Two sprints left", "Risks") + SlideNumber()));
        Assert.Equal(
            "## Slide 1: Progress this month\n\n- Delivery\n  - Alpha on track\n    - Two sprints left\n- Risks\n\nLeft column\n\nRight column\n",
            md);
    }

    [Fact]
    public void Only_slides_are_read_never_the_layout_text_and_placeholders_take_the_layouts_position()
    {
        var md = Markdown(new PptxBuilder().Slide(Text(0, 100, "Above the body") + LayoutBody("Body text") + LayoutTitle("Monthly Update Nov 2026")));
        Assert.DoesNotContain("Click to edit", md);
        Assert.StartsWith("## Slide 1: Monthly Update Nov 2026\n\nAbove the body\n\nBody text\n", md);
    }

    [Fact]
    public void Tables_become_markdown_tables_with_merged_cells_blank_and_pipes_escaped()
    {
        var md = Markdown(new PptxBuilder().Slide(Title("Status") + Table(100, 1000,
            ["Item", "RAG", "Owner"], ["Alpha", "Green", "Sam Rivers"], ["Beta | phase 2", "Amber", "\u0000"])));
        Assert.Contains("| Item | RAG | Owner |\n|---|---|---|\n| Alpha | Green | Sam Rivers |\n| Beta \\| phase 2 | Amber |  |\n", md);
    }

    [Fact]
    public void Charts_give_their_title_and_cached_series()
    {
        var chart = BarChart("Projects by RAG", ["Green", "Amber", "Red"], ("This month", [5, 3, 1]), ("Last month", [4, 4, 1]));
        var md = Markdown(new PptxBuilder().Slide(Title("Dashboard") + ChartFrame(100, 1000), chart: chart));
        Assert.Contains("Chart (bar): Projects by RAG\n\n| Category | This month | Last month |\n|---|---|---|\n| Green | 5 | 4 |\n| Amber | 3 | 4 |\n| Red | 1 | 1 |\n", md);
    }

    [Fact]
    public void A_slide_with_no_readable_text_names_its_pdf_page_and_hidden_slides_are_marked()
    {
        var md = Markdown(new PptxBuilder()
            .Slide(Title("Cover"))
            .Slide(Title("Hidden one") + Text(0, 900, "Backup"), hidden: true)
            .Slide(Title("Summary") + Picture(100, 1000, "Summary graphic")));
        Assert.Contains("## Slide 2: Hidden one (hidden)\n\nBackup\n", md);
        Assert.Contains("## Slide 3: Summary\n\n[image: Summary graphic]\n\n*No readable text on this slide (a picture or embedded object, or empty): see the PDF, page 2.*\n", md);
        Assert.Contains("## Slide 1: Cover\n\n*No readable text", md);
    }

    [Fact]
    public void Notes_follow_the_slide_and_drop_patterns_remove_labels()
    {
        var md = Markdown(new PptxBuilder().Slide(Title("Plan") + Text(100, 1000, "Classified as Internal") + Text(100, 2000, "Ship it"),
            notes: "Say the date twice\nClassified as Internal"), "(?i)^classified as internal$");
        Assert.Equal("## Slide 1: Plan\n\nShip it\n\nNotes:\n\n> Say the date twice\n", md);
    }

    [Fact]
    public void Groups_place_their_children_in_slide_space_and_line_breaks_become_spaces()
    {
        var md = Markdown(new PptxBuilder().Slide(Title("Groups") + Group(0, 5000, Text(0, 0, "In the group")) + Text(0, 3000, "First|br|line two")));
        Assert.Contains("First line two\n\nIn the group\n", md);
    }

    [Fact]
    public void Text_that_markdown_would_read_as_a_heading_is_escaped()
    {
        var md = Markdown(new PptxBuilder().Slide(Title("Escapes") + Text(0, 1000, "# not a heading")));
        Assert.Contains("\\# not a heading", md);
    }

    [Fact]
    public void A_file_that_isnt_a_deck_says_so()
    {
        Assert.Throws<DeckException>(() => Deck.Read("not a zip"u8.ToArray()));
    }

    [Fact]
    public void The_convert_command_writes_a_deck_as_markdown()
    {
        var folder = Path.Combine(Path.GetTempPath(), "spf-convert-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        try
        {
            var deck = Path.Combine(folder, "deck.pptx");
            File.WriteAllBytes(deck, PptxBuilder.Monthly("Update Nov 2026"));
            var output = new StringWriter();
            Assert.Equal(0, Cli.Run(["convert", deck], new CliHost { Out = output, Err = output }));
            Assert.StartsWith("# Example Ltd Monthly Update\n\n## Slide 1: Example Ltd Monthly Update\n\nUpdate Nov 2026\n", output.ToString());
        }
        finally
        {
            Directory.Delete(folder, true);
        }
    }
}

public class PeriodTests
{
    private const string Pattern = Config.DefaultTitle;

    [Theory]
    [InlineData("Monthly Update Nov 2026", "2026-11", "2026-11")]
    [InlineData("Monthly Update 12th Dec 2024", "2024-12", "2024-12")]
    [InlineData("Update 16th Sept 2024", "2024-09", "2024-09")]
    [InlineData("Update Jan/Feb 2026", "2026-02", "2026-01, 2026-02")]
    [InlineData("Update Dec/Jan 2026", "2026-01", "2025-12, 2026-01")]
    [InlineData("Update December 2025", "2025-12", "2025-12")]
    public void A_month_is_read_from_the_title_slide(string text, string period, string covers)
    {
        var p = Periods.Read(text, Pattern)!;
        Assert.Equal(period, p.Key);
        Assert.Equal(covers, p.CoversText);
    }

    [Fact]
    public void Combined_first_files_under_the_first_month()
    {
        Assert.Equal("2026-01", Periods.Read("Update Jan/Feb 2026", Pattern, "first")!.Key);
    }

    [Theory]
    [InlineData("Monthly Update")]
    [InlineData("Maybe 2026")]
    public void No_month_is_no_period(string text) => Assert.Null(Periods.Read(text, Pattern));

    [Fact]
    public void A_settings_pattern_with_a_two_digit_year()
    {
        Assert.Equal("2025-09", Periods.Read("Deck Sept25", @"(?P<month>[A-Za-z]{3,})(?P<year>\d{2})\b")!.Key);
    }
}
