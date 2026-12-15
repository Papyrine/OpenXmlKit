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
[TestFixture]
public class TableSeparatorTests
{
    [Test]
    public void AParagraphAfterATableTakesTheSeparatorsPlace()
    {
        using var document = Document.Create();
        document.Body.AddTable(_ => _.Row("cell"));
        document.Body.Paragraph("after");

        Assert.That(Blocks(document), Is.EqualTo(["table", "after"]));
    }

    [Test]
    public void ATableAtTheEndKeepsItsSeparator()
    {
        using var document = Document.Create();
        document.Body.Paragraph("before");
        document.Body.AddTable(_ => _.Row("cell"));

        Assert.That(Blocks(document), Is.EqualTo(["before", "table", "empty"]));
    }

    [Test]
    public void TwoTablesKeepTheSeparatorBetweenThem()
    {
        using var document = Document.Create();
        document.Body.AddTable(_ => _.Row("first"));
        document.Body.AddTable(_ => _.Row("second"));
        document.Body.Paragraph("after");

        Assert.That(Blocks(document), Is.EqualTo(["table", "empty", "table", "after"]));
        using var read = DocumentAssert.Read(document);
        Assert.That(read.Body.Tables.Count(), Is.EqualTo(2));
    }

    [Test]
    public void AHeadingAfterACursorTableHasNoBlankLineAboveIt()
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

        Assert.That(Blocks(document), Is.EqualTo(["table", "Results", "Body text."]));
    }

    [Test]
    public void AnEmptyParagraphTheCallerAddsIsKept()
    {
        using var document = Document.Create();
        document.Body.AddTable(_ => _.Row("cell"));
        document.Body.AddParagraph();
        document.Body.Paragraph("after");

        // The caller's own blank line is content. What goes is the one the library put there,
        // which is why there is one empty paragraph here and not two.
        Assert.That(Blocks(document), Is.EqualTo(["table", "empty", "after"]));
    }

    [Test]
    public void AnExplicitBlankLineFromTheCursorIsKept()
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

        Assert.That(Blocks(document), Is.EqualTo(["table", "empty", "after"]));
    }

    [Test]
    public void ARawTableGetsASeparatorToo()
    {
        using var document = Document.Create();
        document.Body.AppendElement(Table.Create().Row("first").ToOpenXml());
        document.Body.AppendElement(Table.Create().Row("second").ToOpenXml());

        // Through the escape hatch these used to go in back to back, and were read as one table.
        Assert.That(Blocks(document), Is.EqualTo(["table", "empty", "table", "empty"]));
        using var read = DocumentAssert.Read(document);
        Assert.That(read.Body.Tables.Count(), Is.EqualTo(2));
    }

    [Test]
    public void ARawParagraphAfterATableTakesTheSeparatorsPlace()
    {
        using var document = Document.Create();
        document.Body.Append(Table.Create().Row("cell"));
        document.Body.AppendElement(new W.Paragraph(new W.Run(new W.Text("raw"))));

        Assert.That(Blocks(document), Is.EqualTo(["table", "raw"]));
    }

    [Test]
    public void ASectionBreakAfterATableTakesTheSeparatorsPlace()
    {
        using var document = Document.Create();
        document.Body.AddTable(_ => _.Row("cell"));
        document.Body.AddSection();
        document.Body.Paragraph("next");

        Assert.That(Blocks(document), Is.EqualTo(["table", "section break", "next"]));
    }

    [Test]
    public void HeadersAndFootersDoTheSame()
    {
        using var document = Document.Create();
        // Tables flushed before they go in: the document does not flush header and footer
        // content itself, which is a separate problem from where the separator goes.
        var header = document.Body.Section.AddHeader();
        header.AppendElement(Table.Create().Row("logo").ToOpenXml());
        header.Paragraph("after");

        var footer = document.Body.Section.AddFooter();
        footer.AppendElement(Table.Create().Row("page").ToOpenXml());

        Assert.That(Blocks(header.ToOpenXml()), Is.EqualTo(["table", "after"]));
        Assert.That(Blocks(footer.ToOpenXml()), Is.EqualTo(["table", "empty"]));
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
