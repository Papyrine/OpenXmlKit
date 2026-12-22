using OpenXmlKit.Word;

/// <summary>
/// Formatting the estate needs that the first cut of the format objects did not carry.
/// </summary>
public class FormattingTests
{
    [Test]
    public async Task ProofingLanguageRoundTrips()
    {
        using var document = Document.Create();
        var run = document.Body.AddParagraph().AddRun("colour");
        run.Font.Language = "en-AU";

        var bytes = DocumentAssert.IsValid(document);

        using var read = DocumentView.Open(bytes);
        await Assert.That(read.Body.Paragraphs.Single().Runs.Single().Font.Language).IsEqualTo("en-AU");
    }

    [Test]
    public async Task ProofingLanguageCarriesTheScriptVariantsSeparately()
    {
        using var document = Document.Create();
        var run = document.Body.AddParagraph().AddRun("text");
        run.Font.Language = "en-AU";
        run.Font.LanguageEastAsia = "ja-JP";
        run.Font.LanguageComplexScript = "ar-SA";

        var bytes = DocumentAssert.IsValid(document);

        using var read = DocumentView.Open(bytes);
        var font = read.Body.Paragraphs.Single().Runs.Single().Font;
        await Assert.That(font.Language).IsEqualTo("en-AU");
        await Assert.That(font.LanguageEastAsia).IsEqualTo("ja-JP");
        await Assert.That(font.LanguageComplexScript).IsEqualTo("ar-SA");
    }

    [Test]
    public async Task LanguageOnAStyleResolvesOntoARun()
    {
        using var document = Document.Create();
        document.Styles.SetDefaults(font => font.Language = "en-AU");
        document.Body.AddParagraph("text");

        var bytes = DocumentAssert.IsValid(document);

        using var read = DocumentView.Open(bytes);
        var paragraph = read.Body.Paragraphs.Single();
        var resolved = read.Formatting.FontFor(paragraph.Runs.Single(), paragraph);
        await Assert.That(resolved.Language).IsEqualTo("en-AU");
    }

    [Test]
    public async Task ARaggedRowStatesTheGridItSkips()
    {
        using var document = Document.Create();
        document.Body.AddTable(
            table =>
            {
                table.Columns(Length.FromInches(1), Length.FromInches(1), Length.FromInches(1));
                table.Row("a", "b", "c");
                table.AddRow(
                    row =>
                    {
                        // Every row shares the table's one grid, so a row that starts part-way
                        // across states the gap rather than carrying placeholder cells.
                        row.Format.GridBefore = 2;
                        row.Format.WidthBefore = Width.FromPoints(144);
                        row.Cell("only");
                    });
            });

        var bytes = DocumentAssert.IsValid(document);

        using var read = DocumentView.Open(bytes);
        var ragged = read.Body.Tables.Single().Rows.Last();

        await Assert.That(ragged.Cells.Count()).IsEqualTo(1);
        await Assert.That(ragged.Format.GridBefore).IsEqualTo(2);
        await Assert.That(ragged.Format.WidthBefore).IsEqualTo(Width.FromPoints(144));
    }

    [Test]
    public async Task GridAfterRoundTrips()
    {
        using var document = Document.Create();
        document.Body.AddTable(
            table =>
            {
                table.Row("a", "b");
                table.AddRow(
                    row =>
                    {
                        row.Format.GridAfter = 1;
                        row.Format.WidthAfter = Width.FromPoints(72);
                        row.Cell("only");
                    });
            });

        var bytes = DocumentAssert.IsValid(document);

        using var read = DocumentView.Open(bytes);
        var row = read.Body.Tables.Single().Rows.Last();
        await Assert.That(row.Format.GridAfter).IsEqualTo(1);
        await Assert.That(row.Format.WidthAfter).IsEqualTo(Width.FromPoints(72));
    }

    [Test]
    public async Task ATableCarriesItsAlternativeText()
    {
        using var document = Document.Create();
        document.Body.AddTable(
            table =>
            {
                table.Formatting(
                    format =>
                    {
                        format.Caption = "Commitment details";
                        format.Description = "Source, amount and date for each commitment.";
                    });
                table.Row("a", "b");
            });

        var bytes = DocumentAssert.IsValid(document);

        using var read = DocumentView.Open(bytes);
        var format = read.Body.Tables.Single().Format;
        await Assert.That(format.Caption).IsEqualTo("Commitment details");
        await Assert.That(format.Description).IsEqualTo("Source, amount and date for each commitment.");
    }
}
