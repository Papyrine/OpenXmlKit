using OpenXmlKit.Word;

/// <summary>
/// The empty paragraph after a table, and when it is there.
/// </summary>
/// <remarks>
/// Two tables with nothing between them are read as one, and a container must not end on a table,
/// so a table is followed by an empty paragraph. It used to be one unconditionally, which put a
/// blank line under every table that a paragraph followed — the extra line below a box in a
/// report, above the heading that came next. It is now kept only where it is needed: before another
/// table, and at the end of the container.
/// </remarks>
public class TableSeparatorTests
{
    [Test]
    public async Task AParagraphAfterATableTakesTheSeparatorsPlace()
    {
        using var document = Document.Create();
        document.Body.AddTable(_ => _.Row("cell"));
        document.Body.Paragraph("after");

        await Assert.That(Blocks(document)).IsEquivalentTo(["table", "after"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task ATableAtTheEndKeepsItsSeparator()
    {
        using var document = Document.Create();
        document.Body.Paragraph("before");
        document.Body.AddTable(_ => _.Row("cell"));

        await Assert.That(Blocks(document)).IsEquivalentTo(["before", "table", "empty"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task TwoTablesKeepTheSeparatorBetweenThem()
    {
        using var document = Document.Create();
        document.Body.AddTable(_ => _.Row("first"));
        document.Body.AddTable(_ => _.Row("second"));
        document.Body.Paragraph("after");

        await Assert.That(Blocks(document)).IsEquivalentTo(["table", "empty", "table", "after"], CollectionOrdering.Matching);
        using var read = DocumentAssert.Read(document);
        await Assert.That(read.Body.Tables.Count()).IsEqualTo(2);
    }

    [Test]
    public async Task AHeadingAfterACursorTableHasNoBlankLineAboveIt()
    {
        using var document = Document.Create();
        var builder = document.Builder;
        using (builder.Table())
        {
            builder.InsertCell();
            builder.Write("Program manager");
        }

        builder.Heading(2, "Results");
        builder.Writeln("Body text.");

        await Assert.That(Blocks(document)).IsEquivalentTo(["table", "Results", "Body text."], CollectionOrdering.Matching);
    }

    [Test]
    public async Task AnEmptyParagraphTheCallerAddsIsKept()
    {
        using var document = Document.Create();
        document.Body.AddTable(_ => _.Row("cell"));
        document.Body.AddParagraph();
        document.Body.Paragraph("after");

        // The caller's own blank line is content. What goes is the one the library put there,
        // which is why there is one empty paragraph here and not two.
        await Assert.That(Blocks(document)).IsEquivalentTo(["table", "empty", "after"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task AnExplicitBlankLineFromTheCursorIsKept()
    {
        using var document = Document.Create();
        var builder = document.Builder;
        using (builder.Table())
        {
            builder.InsertCell();
            builder.Write("cell");
        }

        builder.EndParagraph();
        builder.Writeln("after");

        await Assert.That(Blocks(document)).IsEquivalentTo(["table", "empty", "after"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task ARawTableGetsASeparatorToo()
    {
        using var document = Document.Create();
        document.Body.AppendElement(Table.Create().Row("first").ToOpenXml());
        document.Body.AppendElement(Table.Create().Row("second").ToOpenXml());

        // Through the escape hatch these used to go in back to back, and were read as one table.
        await Assert.That(Blocks(document)).IsEquivalentTo(["table", "empty", "table", "empty"], CollectionOrdering.Matching);
        using var read = DocumentAssert.Read(document);
        await Assert.That(read.Body.Tables.Count()).IsEqualTo(2);
    }

    [Test]
    public async Task ARawParagraphAfterATableTakesTheSeparatorsPlace()
    {
        using var document = Document.Create();
        document.Body.Append(Table.Create().Row("cell"));
        document.Body.AppendElement(new W.Paragraph(new W.Run(new W.Text("raw"))));

        await Assert.That(Blocks(document)).IsEquivalentTo(["table", "raw"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task ASectionBreakAfterATableTakesTheSeparatorsPlace()
    {
        using var document = Document.Create();
        document.Body.AddTable(_ => _.Row("cell"));
        document.Body.AddSection();
        document.Body.Paragraph("next");

        await Assert.That(Blocks(document)).IsEquivalentTo(["table", "section break", "next"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task HeadersAndFootersDoTheSame()
    {
        using var document = Document.Create();
        var header = document.Body.Section.AddHeader();
        header.AddTable(_ => _.Row("logo"));
        header.Paragraph("after");

        var footer = document.Body.Section.AddFooter();
        footer.AddTable(_ => _.Row("page"));

        await Assert.That(Blocks(header.ToOpenXml())).IsEquivalentTo(["table", "after"], CollectionOrdering.Matching);
        await Assert.That(Blocks(footer.ToOpenXml())).IsEquivalentTo(["table", "empty"], CollectionOrdering.Matching);
        DocumentAssert.IsValid(document);
    }

    static List<string> Blocks(Document document)
    {
        DocumentAssert.IsValid(document);
        using var stream = new MemoryStream(document.ToArray());
        using var package = WordprocessingDocument.Open(stream, false);
        return Blocks(package.MainDocumentPart!.Document!.Body!);
    }

    static List<string> Blocks(OpenXmlElement container) =>
        container.ChildElements
            .Where(_ => _ is not W.SectionProperties)
            .Select(Describe)
            .ToList();

    static string Describe(OpenXmlElement element)
    {
        if (element is W.Table)
        {
            return "table";
        }

        if (element is W.Paragraph { ParagraphProperties.SectionProperties: not null })
        {
            return "section break";
        }

        if (element.InnerText.Length == 0)
        {
            return "empty";
        }

        return element.InnerText;
    }
}
