namespace SharePointFiles.Tests;

public class ConvertTests
{
    // The converter itself (Deck, DeckMarkdown) and its tests are background-tools-lib's Decks.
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
