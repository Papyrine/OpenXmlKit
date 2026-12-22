using OpenXmlKit.Word;

/// <summary>
/// The empty paragraph after a table nested in a cell, and when it is there.
/// </summary>
/// <remarks>
/// Two tables with nothing between them are read as one, and a cell must not end on a table, so a
/// nested table is followed by an empty paragraph. <c>Cell.AddTable</c> used to append the table and
/// nothing else, leaving the end of the cell to <c>Cell.Flush</c>, so two in a row went in back to
/// back and Word showed one table with every row. The paragraph is kept where it is needed: before
/// another table, and at the end of the cell.
/// </remarks>
public class NestedTableTests
{
    [Test]
    public async Task TwoNestedTablesStayTwoTables()
    {
        using var document = Document.Create();
        var cell = OuterCell(document);
        cell.AddTable(_ => _.Row("first"));
        cell.AddTable(_ => _.Row("second"));

        DocumentAssert.IsValid(document);
        using var read = DocumentAssert.Read(document);
        var view = SingleCell(read);
        await Assert.That(Blocks(view)).IsEquivalentTo(["table", "empty", "table", "empty"], CollectionOrdering.Matching);
        await Assert.That(
            view.Tables.Select(_ => _.Rows.Single().Cells.Single().Text))
            .IsEquivalentTo(["first", "second"], CollectionOrdering.Matching);
        await Assert.That(view.Text).IsEqualTo("first\n\nsecond\n");
    }

    [Test]
    public async Task AParagraphAfterANestedTableTakesTheSeparatorsPlace()
    {
        using var document = Document.Create();
        var cell = OuterCell(document);
        cell.AddTable(_ => _.Row("inner"));
        cell.Paragraph("after");

        await Assert.That(Blocks(document)).IsEquivalentTo(["table", "after"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task ANestedTableAtTheEndOfTheCellKeepsItsSeparator()
    {
        using var document = Document.Create();
        var cell = OuterCell(document);
        cell.Paragraph("before");
        cell.AddTable(_ => _.Row("inner"));

        await Assert.That(Blocks(document)).IsEquivalentTo(["before", "table", "empty"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task AnEmptyParagraphTheCallerAddsIsKept()
    {
        using var document = Document.Create();
        var cell = OuterCell(document);
        cell.AddTable(_ => _.Row("inner"));
        cell.AddParagraph();
        cell.Paragraph("after");

        // The caller's own blank line is content. What goes is the one the library put there,
        // which is why there is one empty paragraph here and not two.
        await Assert.That(Blocks(document)).IsEquivalentTo(["table", "empty", "after"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task ARawTableGetsASeparatorToo()
    {
        using var document = Document.Create();
        OuterCell(document)
            .AppendElement(Table.Create().Row("first").ToOpenXml())
            .AppendElement(Table.Create().Row("second").ToOpenXml());

        DocumentAssert.IsValid(document);
        using var read = DocumentAssert.Read(document);
        var view = SingleCell(read);
        await Assert.That(Blocks(view)).IsEquivalentTo(["table", "empty", "table", "empty"], CollectionOrdering.Matching);
        await Assert.That(view.Tables.Count()).IsEqualTo(2);
    }

    [Test]
    public async Task ARawParagraphAfterANestedTableTakesTheSeparatorsPlace()
    {
        using var document = Document.Create();
        var cell = OuterCell(document);
        cell.AddTable(_ => _.Row("inner"));
        cell.AppendElement(new W.Paragraph(new W.Run(new W.Text("raw"))));

        await Assert.That(Blocks(document)).IsEquivalentTo(["table", "raw"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task ASeparatorWrittenIntoIsKept()
    {
        using var document = Document.Create();
        var cell = OuterCell(document);
        cell.AddTable(_ => _.Row("inner"));

        // Through the escape hatch the separator is just the cell's last paragraph, and once
        // something is written into it, it is content.
        cell.ToOpenXml().LastChild!.AppendChild(new W.Run(new W.Text("written")));
        cell.Paragraph("after");

        await Assert.That(Blocks(document)).IsEquivalentTo(["table", "written", "after"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task ACursorCellHasNoEmptyParagraphAboveItsContent()
    {
        // The cursor writes into a cell through Cell.Container after opening it, so nothing the
        // cell does on its own may put a paragraph in first.
        using var document = Document.Create();
        var builder = document.Builder;
        using (builder.Table())
        {
            builder.InsertCell();
            builder.Write("cell");
        }

        await Assert.That(Blocks(document)).IsEquivalentTo(["cell"], CollectionOrdering.Matching);
    }

    static Cell OuterCell(Document document) =>
        document.Body.AddTable().AddRow().AddCell();

    static CellView SingleCell(DocumentView read) =>
        read.Body.Tables.Single().Rows.Single().Cells.Single();

    static List<string> Blocks(Document document)
    {
        DocumentAssert.IsValid(document);
        using var read = DocumentAssert.Read(document);
        return Blocks(SingleCell(read));
    }

    static List<string> Blocks(CellView cell) =>
        cell.ToOpenXml().ChildElements
            .Where(_ => _ is not W.TableCellProperties)
            .Select(Describe)
            .ToList();

    static string Describe(OpenXmlElement element)
    {
        if (element is W.Table)
        {
            return "table";
        }

        if (element.InnerText.Length == 0)
        {
            return "empty";
        }

        return element.InnerText;
    }
}
