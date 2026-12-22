using OpenXmlKit.Word;

/// <summary>
/// Everything the build API can write, read back.
/// </summary>
/// <remarks>
/// The read half is a separate type hierarchy from the build half, which makes it possible for the
/// two to drift: a document could carry a link, a picture or a footnote that nothing on the read
/// side could reach. Each test here writes with one API and asserts with the other, so a gap
/// between them fails rather than going unnoticed.
/// </remarks>
public class ReadContentTests
{
    [Test]
    public async Task LinksAreReadable()
    {
        using var document = Document.Create();
        document.Body.AddParagraph().AddLink(document, "https://example.org/report", "the report");
        document.Body.AddParagraph().AddAnchorLink(document, "Summary", "see the summary");

        using var read = DocumentAssert.Read(document);
        var paragraphs = read.Body.Paragraphs.ToList();

        var external = paragraphs[0].Hyperlinks.Single();
        await Assert.That(external.Url).IsEqualTo("https://example.org/report");
        await Assert.That(external.Text).IsEqualTo("the report");
        await Assert.That(external.Anchor).IsNull();

        var internalLink = paragraphs[1].Hyperlinks.Single();
        await Assert.That(internalLink.Anchor).IsEqualTo("Summary");
        await Assert.That(internalLink.Url).IsNull();
        await Assert.That(internalLink.Text).IsEqualTo("see the summary");
    }

    [Test]
    public async Task PicturesAreReadable()
    {
        var png = SamplePng.Create(40, 20);

        using var document = Document.Create();
        document.Body.AddParagraph()
            .AddImage(document, png, width: Length.FromInches(2), description: "A chart");

        using var read = DocumentAssert.Read(document);
        var image = read.Body.Paragraphs.Single().Images.Single();

        await Assert.That(image.Description).IsEqualTo("A chart");
        await Assert.That(image.IsFloating).IsFalse();
        await Assert.That(image.Width.TotalInches).IsEqualTo(2).Within(0.001);
        // Height was not given, so it followed the image's own 2:1 aspect ratio.
        await Assert.That(image.Height.TotalInches).IsEqualTo(1).Within(0.001);
        await Assert.That(image.ContentType).Contains("png");
        await Assert.That(image.GetBytes()).IsEquivalentTo(png, CollectionOrdering.Matching);
    }

    [Test]
    public async Task AFloatedPictureSaysSo()
    {
        using var document = Document.Create();
        document.Body.AddParagraph()
            .AddImage(document, SamplePng.Create(10, 10), wrap: ImageWrap.Right);

        using var read = DocumentAssert.Read(document);
        await Assert.That(read.Body.Paragraphs.Single().Images.Single().IsFloating).IsTrue();
    }

    [Test]
    public async Task FieldsAreReadableWithTheirCachedValue()
    {
        using var document = Document.Create();
        document.Body.AddParagraph().AddPageNumber();
        document.Body.AddParagraph().AddPageReference("Summary", "12");

        using var read = DocumentAssert.Read(document);
        var paragraphs = read.Body.Paragraphs.ToList();

        await Assert.That(paragraphs[0].Fields.Single().Code).IsEqualTo("PAGE");

        var reference = paragraphs[1].Fields.Single();
        await Assert.That(reference.Code).IsEqualTo(@"PAGEREF Summary \h");
        await Assert.That(reference.Value).IsEqualTo("12");
    }

    [Test]
    public async Task FootnotesAreReadable()
    {
        using var document = Document.Create();
        document.Body.AddParagraph("Revenue rose.")
            .AddFootnote(document, _ => _.AddParagraph("Against the revised schedule."));

        using var read = DocumentAssert.Read(document);
        var footnote = read.Footnotes.Single();

        await Assert.That(footnote.Text).Contains("Against the revised schedule.");

        // The separator and continuation-separator notes Word requires are machinery, not content.
        await Assert.That(read.Footnotes.Count()).IsEqualTo(1);

        var reference = read.Body.Paragraphs.Single().FootnoteReferences.Single();
        await Assert.That(reference).IsEqualTo(footnote.Id);
    }

    [Test]
    public async Task AListResolvesToTheMarkerItDraws()
    {
        using var document = Document.Create();
        var numbered = document.Numbering.AddNumbered();
        var paragraph = document.Body.AddParagraph("first");
        paragraph.Format.List = numbered.At();

        using var read = DocumentAssert.Read(document);
        var membership = read.Body.Paragraphs.Single().List!.Value;

        // Reading the membership alone says only "list n, level 0" — which is not enough to know
        // whether that renders as "1." or as a bullet.
        var level = read.Numbering.LevelFor(membership)!;
        await Assert.That(level.Format).IsEqualTo(NumberFormat.Decimal);
        await Assert.That(level.Text).IsEqualTo("%1.");
        await Assert.That(level.StartAt).IsEqualTo(1);
    }

    [Test]
    public async Task ABulletResolvesToItsGlyphAndFont()
    {
        using var document = Document.Create();
        var bullets = document.Numbering.AddBullet();
        var paragraph = document.Body.AddParagraph("point");
        paragraph.Format.List = bullets.At();

        using var read = DocumentAssert.Read(document);
        var level = read.Numbering.LevelFor(read.Body.Paragraphs.Single().List!.Value)!;

        await Assert.That(level.Format).IsEqualTo(NumberFormat.Bullet);
        // The glyph comes from the font named on the level rather than from the paragraph's own.
        await Assert.That(level.Font.Name).IsEqualTo("Symbol");
        await Assert.That(level.Hanging.TotalInches).IsEqualTo(0.25).Within(0.001);
    }

    [Test]
    public async Task EveryBlockContainerIsReachable()
    {
        using var document = Document.Create();
        document.Body.AddParagraph("body text")
            .AddFootnote(document, _ => _.AddParagraph("note text"));
        var section = document.Body.Section;
        section.AddHeader().AddParagraph("header text");
        section.AddFooter().AddParagraph("footer text");

        using var read = DocumentAssert.Read(document);
        var text = read.Containers.Select(_ => _.Value.Text).ToList();

        // Body alone reports the letterhead and every footnote as absent.
        await Assert.That(text.Any(_ => _.Contains("body text"))).IsTrue();
        await Assert.That(text.Any(_ => _.Contains("header text"))).IsTrue();
        await Assert.That(text.Any(_ => _.Contains("footer text"))).IsTrue();
        await Assert.That(text.Any(_ => _.Contains("note text"))).IsTrue();
    }

    [Test]
    public async Task AStyleTableFormatIsReadable()
    {
        using var document = Document.Create();
        document.Styles.Add(
            StyleKind.Table,
            "Branded",
            "Branded",
            style =>
            {
                style.IsQuickStyle = true;
                style.TableFormat.Borders.SetAll(BorderStyle.Single, Length.FromPoints(0.5));
                style.TableFormat.SetDefaultMargins(Length.FromPoints(4), Length.FromPoints(2));
            });

        using var read = DocumentAssert.Read(document);
        var style = read.Styles["Branded"]!.Value;

        await Assert.That(style.IsQuickStyle).IsTrue();
        await Assert.That(style.TableFormat.Borders.Top.Style).IsEqualTo(BorderStyle.Single);
        await Assert.That(style.TableFormat.DefaultLeftMargin!.Value.TotalPoints).IsEqualTo(4);
    }
}
