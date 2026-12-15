/// <summary>
/// Headers and footers are block containers with the same deferred formatting as the body, so
/// what is written into them has to be reached by the document's flush like everything else.
/// </summary>
/// <remarks>
/// They used to be handed out and forgotten. The paragraphs and tables went in — their elements
/// are appended as they are added — but nothing flushed them, so a paragraph style, an alignment
/// and a table's <c>tblPr</c> and <c>tblGrid</c> were silently missing, and the last of those made
/// the document one the validator rejects.
/// </remarks>
[TestFixture]
public class HeaderFooterTests
{
    [Test]
    public void HeaderContentIsFlushed()
    {
        using var document = Document.Create();
        document.Styles.EnsureBuiltIn(BuiltInStyle.Header);
        Fill(document.Body.Section.AddHeader(), "Header");
        document.Body.Paragraph("Body.");

        DocumentAssert.IsValid(document);
        using var read = DocumentAssert.Read(document);
        AssertLanded(read.Sections.Single().Headers.Single().Value, "Header");
    }

    [Test]
    public void FooterContentIsFlushed()
    {
        using var document = Document.Create();
        document.Styles.EnsureBuiltIn(BuiltInStyle.Footer);
        Fill(document.Body.Section.AddFooter(), "Footer");
        document.Body.Paragraph("Body.");

        DocumentAssert.IsValid(document);
        using var read = DocumentAssert.Read(document);
        AssertLanded(read.Sections.Single().Footers.Single().Value, "Footer");
    }

    [Test]
    public void FormattingSetAfterTheContentIsAddedLands()
    {
        using var document = Document.Create();
        document.Styles.EnsureBuiltIn(BuiltInStyle.Header);
        var section = document.Body.Section;
        var header = section.AddHeader();
        var footer = section.AddFooter();

        var styled = header.AddParagraph("OFFICIAL");
        var table = header.AddTable();
        table.Row("cell");
        var aligned = footer.AddParagraph("Page");
        document.Body.Paragraph("Body.");

        // Everything is in place before any of the formatting is stated, which is the order the
        // deferred design exists to allow.
        styled.Style("Header");
        table.Width(Width.Percent(100));
        aligned.Alignment(ParagraphAlignment.Right);

        DocumentAssert.IsValid(document);
        using var read = DocumentAssert.Read(document);
        var sectionView = read.Sections.Single();
        var headerView = sectionView.Headers.Single().Value;
        Assert.That(headerView.Paragraphs.First().StyleId, Is.EqualTo("Header"));
        Assert.That(headerView.Tables.Single().Format.Width, Is.EqualTo(Width.Percent(100)));
        Assert.That(
            sectionView.Footers.Single().Value.Paragraphs.Single().Format.Alignment,
            Is.EqualTo(ParagraphAlignment.Right));
    }

    [Test]
    public void EditsAfterAFlushStillLandWithoutDuplicating()
    {
        using var document = Document.Create();
        var header = document.Body.Section.AddHeader();
        var paragraph = header.AddParagraph("OFFICIAL");
        var table = header.AddTable();
        table.Row("cell");

        // Saving flushes, and a caller is free to carry on editing afterwards.
        _ = document.ToArray();
        paragraph.Alignment(ParagraphAlignment.Center);
        table.Width(Width.Percent(100));

        DocumentAssert.IsValid(document);
        using var read = DocumentAssert.Read(document);
        var headerView = read.Sections.Single().Headers.Single().Value;
        Assert.That(headerView.Paragraphs.First().Format.Alignment, Is.EqualTo(ParagraphAlignment.Center));
        Assert.That(headerView.Tables.Single().Format.Width, Is.EqualTo(Width.Percent(100)));

        // A flush rebuilds the properties rather than adding to them, so two leave one of each.
        var element = headerView.ToOpenXml();
        Assert.That(element.Elements<W.Paragraph>().First().Elements<W.ParagraphProperties>().Count(), Is.EqualTo(1));
        var tableElement = element.Elements<W.Table>().Single();
        Assert.That(tableElement.Elements<W.TableProperties>().Count(), Is.EqualTo(1));
        Assert.That(tableElement.Elements<W.TableGrid>().Count(), Is.EqualTo(1));
    }

    [Test]
    public void AHeaderOnASectionLaterClosedIsStillFlushed()
    {
        using var document = Document.Create();
        var paragraph = document.Body.Section.AddHeader().AddParagraph("OFFICIAL");
        document.Body.Paragraph("First section.");

        // AddSection moves the current section properties onto a paragraph mark and starts a new
        // set, so the wrapper that handed the header out is no longer the body's section.
        document.Body.AddSection();
        document.Body.Paragraph("Second section.");
        paragraph.Alignment(ParagraphAlignment.Center);

        DocumentAssert.IsValid(document);
        using var read = DocumentAssert.Read(document);
        var header = read.Sections.First().Headers.Single().Value;
        Assert.That(header.Paragraphs.Single().Format.Alignment, Is.EqualTo(ParagraphAlignment.Center));
    }

    [Test]
    public void ATableTheCursorWritesIntoAHeaderIsFlushed()
    {
        using var document = Document.Create();
        var builder = document.Builder;
        builder.MoveToHeader();
        using (builder.Table())
        using (builder.Row())
        {
            builder.InsertCell();
            builder.Write("cell");
        }

        builder.MoveToBody();
        builder.Writeln("Body.");

        DocumentAssert.IsValid(document);
        using var read = DocumentAssert.Read(document);
        var table = read.Sections.Single().Headers.Single().Value.Tables.Single();
        Assert.That(table.Text, Does.Contain("cell"));
        Assert.That(table.ToOpenXml().GetFirstChild<W.TableGrid>(), Is.Not.Null);
    }

    [Test]
    public void ToOpenXmlAppliesPendingFormatting()
    {
        using var document = Document.Create();
        var header = document.Body.Section.AddHeader();
        header.Paragraph("OFFICIAL", "Header");

        var element = header.ToOpenXml();

        Assert.That(element.Descendants<W.ParagraphStyleId>().Single().Val?.Value, Is.EqualTo("Header"));
    }

    [Test]
    public void ReplacingAHeaderOrFooterRemovesThePartItReplaced()
    {
        using var document = Document.Create();
        var section = document.Body.Section;
        var replaced = section.AddHeader();
        replaced.Paragraph("first header");
        section.AddFooter().Paragraph("first footer");
        section.AddHeader().Paragraph("second header");
        section.AddFooter().Paragraph("second footer");
        document.Body.Paragraph("Body.");

        // Writing into a header after it has been replaced reaches nothing, and breaks nothing.
        replaced.AddParagraph("late").Alignment(ParagraphAlignment.Center);

        var bytes = DocumentAssert.IsValid(document);
        Assert.That(PartCount<HeaderPart>(bytes), Is.EqualTo(1));
        Assert.That(PartCount<FooterPart>(bytes), Is.EqualTo(1));

        using var read = DocumentView.Open(bytes);
        var sectionView = read.Sections.Single();
        Assert.That(sectionView.Headers.Single().Value.Text, Is.EqualTo("second header"));
        Assert.That(sectionView.Footers.Single().Value.Text, Is.EqualTo("second footer"));
    }

    [Test]
    public void ReplacingOneKindLeavesTheOthers()
    {
        using var document = Document.Create();
        var section = document.Body.Section;
        section.AddHeader().Paragraph("every page");
        section.AddHeader(HeaderFooterKind.First).Paragraph("first draft");
        section.AddHeader(HeaderFooterKind.First).Paragraph("cover");
        document.Body.Paragraph("Body.");

        var bytes = DocumentAssert.IsValid(document);
        Assert.That(PartCount<HeaderPart>(bytes), Is.EqualTo(2));

        using var read = DocumentView.Open(bytes);
        var headers = read.Sections.Single().Headers.ToDictionary(_ => _.Key, _ => _.Value.Text);
        Assert.That(headers[HeaderFooterKind.Default], Is.EqualTo("every page"));
        Assert.That(headers[HeaderFooterKind.First], Is.EqualTo("cover"));
    }

    [Test]
    public void AHeaderAnEarlierSectionStillUsesIsKept()
    {
        using var document = Document.Create();
        document.Body.Section.AddHeader().Paragraph("shared");
        document.Body.Paragraph("First section.");

        // A new section starts with the references of the one before it, so replacing its header
        // takes the reference away from it alone; the first section is still using the part.
        document.Body.AddSection().AddHeader().Paragraph("second");
        document.Body.Paragraph("Second section.");

        var bytes = DocumentAssert.IsValid(document);
        Assert.That(PartCount<HeaderPart>(bytes), Is.EqualTo(2));

        using var read = DocumentView.Open(bytes);
        var sections = read.Sections.ToList();
        Assert.That(sections[0].Headers.Single().Value.Text, Is.EqualTo("shared"));
        Assert.That(sections[1].Headers.Single().Value.Text, Is.EqualTo("second"));
    }

    [Test]
    public void APartAnotherKindStillPointsAtIsKept()
    {
        using var document = Document.Create();
        var section = document.Body.Section;
        section.AddHeader().Paragraph("shared");
        document.Body.Paragraph("Body.");

        // One part serving two kinds, as a template can have it: the first page uses the same
        // header as every other page.
        var properties = section.ToOpenXml();
        var shared = properties.Elements<W.HeaderReference>().Single().Id!.Value;
        properties.PrependChild(
            new W.HeaderReference
            {
                Type = W.HeaderFooterValues.First,
                Id = shared
            });
        section.PageSetup.DifferentFirstPage = true;

        section.AddHeader().Paragraph("every page");

        var bytes = DocumentAssert.IsValid(document);
        Assert.That(PartCount<HeaderPart>(bytes), Is.EqualTo(2));

        using var read = DocumentView.Open(bytes);
        var headers = read.Sections.Single().Headers.ToDictionary(_ => _.Key, _ => _.Value.Text);
        Assert.That(headers[HeaderFooterKind.First], Is.EqualTo("shared"));
        Assert.That(headers[HeaderFooterKind.Default], Is.EqualTo("every page"));
    }

    [Test]
    public void ReplacingATemplatesHeaderRemovesItsPart()
    {
        byte[] template;
        using (var source = Document.Create())
        {
            source.Body.Section.AddHeader().Paragraph("template header");
            source.Body.Paragraph("Template body.");
            template = source.ToArray();
        }

        using var document = Document.OpenForAppend(template);
        document.Body.Section.AddHeader().Paragraph("replacement");

        var bytes = DocumentAssert.IsValid(document);
        Assert.That(PartCount<HeaderPart>(bytes), Is.EqualTo(1));

        using var read = DocumentView.Open(bytes);
        Assert.That(read.Sections.Single().Headers.Single().Value.Text, Is.EqualTo("replacement"));
    }

    static int PartCount<T>(byte[] bytes)
        where T : OpenXmlPart
    {
        using var stream = new MemoryStream(bytes);
        using var package = WordprocessingDocument.Open(stream, false);
        return package.MainDocumentPart!.GetPartsOfType<T>().Count();
    }

    static void Fill(HeaderFooter container, string styleId) =>
        container
            .Paragraph("OFFICIAL", styleId)
            .AddParagraph(_ => _.Alignment(ParagraphAlignment.Center).Append("Centred"))
            .AddTable(_ => _.Row("cell"));

    static void AssertLanded(BlockContainerView container, string styleId)
    {
        var paragraphs = container.Paragraphs.ToList();
        Assert.That(paragraphs[0].StyleId, Is.EqualTo(styleId));
        Assert.That(paragraphs[1].Format.Alignment, Is.EqualTo(ParagraphAlignment.Center));

        // tblPr is required by CT_Tbl and tblGrid carries the column widths; both are written by
        // the table's flush and nowhere else.
        var table = container.Tables.Single();
        Assert.That(table.Text, Does.Contain("cell"));
        var element = table.ToOpenXml();
        Assert.That(element.GetFirstChild<W.TableProperties>(), Is.Not.Null);
        Assert.That(element.GetFirstChild<W.TableGrid>(), Is.Not.Null);
    }
}
