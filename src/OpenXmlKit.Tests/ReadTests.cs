using OpenXmlKit.Word;

public class ReadTests
{
    [Test]
    public async Task RoundTripsContentAndFormatting()
    {
        byte[] bytes;
        using (var written = Document.Create())
        {
            written.Body.Paragraph("Heading", "Heading1");
            written.Body.AddParagraph(
                _ => _
                    .Append("bold ", font => font.Bold = true)
                    .Append("normal"));
            written.Body.AddTable(
                _ => _
                    .Width(Width.Percent(100))
                    .HeaderRow("Name", "Value")
                    .Row("a", "1"));
            bytes = written.ToArray();
        }

        using var read = DocumentView.Open(bytes);

        var paragraphs = read.Body.Paragraphs.ToList();
        await Assert.That(paragraphs[0].StyleId).IsEqualTo("Heading1");
        await Assert.That(paragraphs[1].Text).IsEqualTo("bold normal");
        await Assert.That(paragraphs[1].Runs.First().Font.Bold.IsOn).IsTrue();
        await Assert.That(paragraphs[1].Runs.Last().Font.Bold.IsSet).IsFalse();

        var table = read.Body.Tables.Single();
        await Assert.That(table.Format.Width).IsEqualTo(Width.Percent(100));
        await Assert.That(table.Rows.First().IsHeader).IsTrue();
        await Assert.That(table.Rows.Last().Cells.Select(_ => _.Text)).IsEquivalentTo(["a", "1"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task UnitsSurviveTheRoundTrip()
    {
        byte[] bytes;
        using (var written = Document.Create())
        {
            var paragraph = written.Body.AddParagraph("sized");
            paragraph.Format.LeftIndent = Length.FromCentimeters(2);
            paragraph.Format.SpaceAfter = Length.FromPoints(6);
            paragraph.AddRun("text").Font.Size = Length.FromPoints(13.5);
            bytes = written.ToArray();
        }

        using var read = DocumentView.Open(bytes);
        var sized = read.Body.Paragraphs.Single();

        // Twips and half-points are both integers, so a round trip is exact only where the value
        // lands on one. 13.5pt is 27 half-points, and 2cm is 1134 twips.
        await Assert.That(sized.Format.SpaceAfter!.Value.TotalPoints).IsEqualTo(6);
        await Assert.That(sized.Format.LeftIndent!.Value.TotalCentimeters).IsEqualTo(2).Within(0.001);
        await Assert.That(sized.Runs.Last().Font.Size!.Value.TotalPoints).IsEqualTo(13.5);
    }

    [Test]
    public async Task EffectiveFontWalksTheBasedOnChain()
    {
        using var read = Read(
            document =>
            {
                document.Styles.SetDefaults(font => font.Name = "Calibri");
                document.Styles.Add(
                    StyleKind.Paragraph,
                    "Base",
                    "Base",
                    style =>
                    {
                        style.Font.Size = Length.FromPoints(10);
                        style.Font.Italic = Toggle.On;
                    });
                document.Styles.Add(
                    StyleKind.Paragraph,
                    "Derived",
                    "Derived",
                    style =>
                    {
                        style.BasedOn = "Base";
                        style.Font.Size = Length.FromPoints(14);
                    });
                document.Body.Paragraph("text", "Derived");
            });

        var paragraph = read.Body.Paragraphs.Single();
        var font = read.Formatting.FontFor(paragraph.Runs.Single(), paragraph);

        // Name from the document defaults, italic from the base style, size from the derived one:
        // each level overlays only what it states.
        await Assert.That(font.Name).IsEqualTo("Calibri");
        await Assert.That(font.Italic.IsOn).IsTrue();
        await Assert.That(font.Size!.Value.TotalPoints).IsEqualTo(14);
    }

    [Test]
    public async Task DirectFormattingBeatsEveryStyle()
    {
        using var read = Read(
            document =>
            {
                document.Styles.Add(StyleKind.Paragraph, "Loud", "Loud", style => style.Font.Bold = Toggle.On);
                var paragraph = document.Body.AddParagraph();
                paragraph.Style("Loud");
                paragraph.AddRun("quiet").Font.Bold = Toggle.Off;
            });

        var paragraph = read.Body.Paragraphs.Single();
        var font = read.Formatting.FontFor(paragraph.Runs.Single(), paragraph);

        // The three-state toggle earning its keep: a plain bool could not express this, because
        // its false is indistinguishable from having said nothing.
        await Assert.That(font.Bold.IsOff).IsTrue();
    }

    [Test]
    public async Task ParagraphStyleOutranksTableStyle()
    {
        using var read = Read(
            document =>
            {
                document.Styles.Add(StyleKind.Table, "Branded", "Branded", style => style.Font.Name = "Georgia");
                document.Styles.Add(StyleKind.Paragraph, "Normal", "Normal", style => style.Font.Name = "Calibri");
                document.Body.Paragraph("cell text", "Normal");
            });

        var paragraph = read.Body.Paragraphs.Single();
        var font = read.Formatting.FontFor(paragraph.Runs.Single(), paragraph, tableStyleId: "Branded");

        // The precedence rule that catches everybody: a table style sits below the paragraph style,
        // so branding a table through its table style alone loses to whatever Normal says. Naming
        // it here rather than leaving it to be rediscovered is most of why the resolver exists.
        await Assert.That(font.Name).IsEqualTo("Calibri");
    }

    [Test]
    public async Task EffectiveFormatCarriesTheStyleThatSuppliedIt()
    {
        using var read = Read(
            document =>
            {
                document.Styles.Add(
                    StyleKind.Paragraph,
                    "Quote",
                    "Quote",
                    style =>
                    {
                        style.ParagraphFormat.LeftIndent = Length.FromInches(0.5);
                        style.ParagraphFormat.Alignment = ParagraphAlignment.Center;
                    });
                var paragraph = document.Body.AddParagraph("quoted");
                paragraph.Style("Quote");
                paragraph.Format.Alignment = ParagraphAlignment.Right;
            });

        var format = read.Formatting.FormatFor(read.Body.Paragraphs.Single());

        await Assert.That(format.LeftIndent!.Value.TotalInches).IsEqualTo(0.5).Within(0.001);
        await Assert.That(format.Alignment).IsEqualTo(ParagraphAlignment.Right);
        await Assert.That(format.StyleId).IsEqualTo("Quote");
    }

    [Test]
    public async Task AStyleChainThatLoopsDoesNotHang()
    {
        using var read = Read(
            document =>
            {
                document.Styles.Add(StyleKind.Paragraph, "A", "A", style => style.BasedOn = "B");
                document.Styles.Add(StyleKind.Paragraph, "B", "B", style => style.BasedOn = "A");
                document.Body.Paragraph("text", "A");
            });

        var paragraph = read.Body.Paragraphs.Single();

        // A hand-edited template can carry a cycle, and walking it naively never terminates.
        await Assert.That(
            () => read.Formatting.FontFor(paragraph.Runs.Single(), paragraph))
            .ThrowsNothing();
    }

    [Test]
    public async Task SectionsAndPageSetupAreReadBack()
    {
        using var read = Read(
            document =>
            {
                document.Body.Section.PageSetup.SetA4();
                document.Body.Paragraph("Portrait.");
                document.Body.AddSection().PageSetup.SetA4(PageOrientation.Landscape);
                document.Body.Paragraph("Landscape.");
            });

        var sections = read.Sections.ToList();

        await Assert.That(sections).Count().IsEqualTo(2);
        await Assert.That(sections[0].PageSetup.Orientation).IsEqualTo(PageOrientation.Portrait);
        await Assert.That(sections[1].PageSetup.Orientation).IsEqualTo(PageOrientation.Landscape);
    }

    [Test]
    public async Task HeadersAreReachableFromTheirSection()
    {
        using var read = Read(
            document =>
            {
                document.Body.Section.AddHeader().Paragraph("OFFICIAL");
                document.Body.Paragraph("Body.");
            });

        var header = read.Sections.Last().Headers.Single();

        await Assert.That(header.Key).IsEqualTo(HeaderFooterKind.Default);
        await Assert.That(header.Value.Text).IsEqualTo("OFFICIAL");
    }

    [Test]
    public async Task StylesAreReadBackWithTheirInheritance()
    {
        using var read = Read(document => document.Styles.EnsureBuiltIn(BuiltInStyle.TableGrid));

        var grid = read.Styles[BuiltInStyle.TableGrid];

        await Assert.That(grid).IsNotNull();
        await Assert.That(grid!.Value.BasedOn).IsEqualTo("TableNormal");
        await Assert.That(grid.Value.Kind).IsEqualTo(StyleKind.Table);
    }

    [Test]
    public async Task BookmarksAreReadBack()
    {
        using var read = Read(
            document => document.Body.AddParagraph()
                .AddBookmark(document, "du3", _ => _.Append("The third update")));

        await Assert.That(read.Body.Paragraphs.Single().BookmarkNames).IsEquivalentTo(["du3"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task OpeningADocumentContinuesItsNumberingIdsRatherThanColliding()
    {
        byte[] bytes;
        int firstId;
        using (var written = Document.Create())
        {
            var list = written.Numbering.AddNumbered();
            firstId = list.NumberingId;
            written.Builder.ListItem(list).Writeln("one");
            bytes = written.ToArray();
        }

        // An expandable stream, because appending means writing back: a MemoryStream built over a
        // byte array is fixed-size and fails on the first write with an obscure message.
        var editable = new MemoryStream();
        editable.Write(bytes, 0, bytes.Length);
        editable.Position = 0;

        using var reopened = Document.OpenForAppend(editable);
        var second = reopened.Numbering.AddBullet();

        // Continuing rather than restarting is what stops a second call quietly taking over the
        // numbering of the first.
        await Assert.That(second.NumberingId).IsGreaterThan(firstId);
    }

    static DocumentView Read(Action<Document> build)
    {
        using var document = Document.Create();
        build(document);
        return DocumentView.Open(document.ToArray());
    }
}
