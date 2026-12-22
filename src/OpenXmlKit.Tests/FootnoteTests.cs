using OpenXmlKit.Word;

/// <summary>
/// A footnote's body is a block container with the same deferred formatting as the body, so what
/// is written into it has to be reached by the document's flush like everything else.
/// </summary>
/// <remarks>
/// It used to be flushed once, at the end of <c>AddFootnote</c>, and then forgotten. Formatting set
/// inside the content callback landed; anything the callback kept hold of and changed afterwards —
/// a paragraph, a table, or the container itself — did not, and a table added through a kept
/// container had no <c>tblPr</c> or <c>tblGrid</c>, which the validator rejects.
/// </remarks>
public class FootnoteTests
{
    [Test]
    public async Task FormattingSetAfterAddFootnoteReturnsLands()
    {
        using var document = Document.Create();
        Paragraph? note = null;
        Table? table = null;
        document.Body.AddParagraph("Revenue rose.")
            .AddFootnote(
                document,
                _ =>
                {
                    note = _.AddParagraph("Against the revised schedule.");
                    table = _.AddTable();
                    table.Row("cell");
                });

        note!.Alignment(ParagraphAlignment.Center);
        table!.Width(Width.Percent(100));

        DocumentAssert.IsValid(document);
        using var read = DocumentAssert.Read(document);
        var paragraphs = read.Footnotes.Single().Body.Paragraphs.ToList();

        // The note's own first paragraph, which carries the number, is flushed the same way.
        await Assert.That(paragraphs[0].StyleId).IsEqualTo("FootnoteText");
        await Assert.That(paragraphs[1].Text).IsEqualTo("Against the revised schedule.");
        await Assert.That(paragraphs[1].Format.Alignment).IsEqualTo(ParagraphAlignment.Center);
        await Assert.That(
            read.Footnotes.Single().Body.Tables.Single().Format.Width)
            .IsEqualTo(Width.Percent(100));
    }

    [Test]
    public async Task ContentAddedThroughAKeptContainerIsFlushed()
    {
        using var document = Document.Create();
        BlockContainer? container = null;
        document.Body.AddParagraph("Revenue rose.")
            .AddFootnote(document, _ => container = _);

        container!.AddTable().Row("cell");

        DocumentAssert.IsValid(document);
        using var read = DocumentAssert.Read(document);
        var table = read.Footnotes.Single().Body.Tables.Single();
        await Assert.That(table.Text).Contains("cell");
        var element = table.ToOpenXml();
        await Assert.That(element.GetFirstChild<W.TableProperties>()).IsNotNull();
        await Assert.That(element.GetFirstChild<W.TableGrid>()).IsNotNull();
    }

    [Test]
    public async Task EditsAfterASaveLandWithoutDuplicating()
    {
        using var document = Document.Create();
        Paragraph? note = null;
        document.Body.AddParagraph("Revenue rose.")
            .AddFootnote(document, _ => note = _.AddParagraph("Against the revised schedule."));

        // Saving flushes, and a caller is free to carry on editing afterwards.
        _ = document.ToArray();
        note!.Alignment(ParagraphAlignment.Right);

        DocumentAssert.IsValid(document);
        using var read = DocumentAssert.Read(document);
        var footnote = read.Footnotes.Single();
        await Assert.That(footnote.Body.Paragraphs.Last().Format.Alignment).IsEqualTo(ParagraphAlignment.Right);

        // A flush rebuilds the properties rather than adding to them, so two leave one of each.
        foreach (var paragraph in footnote.ToOpenXml().Elements<W.Paragraph>())
        {
            await Assert.That(paragraph.Elements<W.ParagraphProperties>().Count()).IsEqualTo(1);
        }
    }
}
