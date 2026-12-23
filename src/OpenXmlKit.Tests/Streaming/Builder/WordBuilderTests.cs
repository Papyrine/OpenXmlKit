using DocumentFormat.OpenXml.Wordprocessing;

public class WordBuilderTests
{
    [Test]
    public async Task RoundTrips()
    {
        using var stream = new MemoryStream();

        await using (var word = new StreamingWordDocumentBuilder(stream, leaveOpen: true))
        {
            word.AddStyles(
                new(
                    new Style(
                        new StyleName
                        {
                            Val = "Heading 1"
                        },
                        new BasedOn
                        {
                            Val = "Normal"
                        },
                        new NextParagraphStyle
                        {
                            Val = "Normal"
                        },
                        new StyleRunProperties(
                            new Bold(),
                            new FontSize
                            {
                                Val = "32"
                            }))
                    {
                        Type = StyleValues.Paragraph,
                        StyleId = "Heading1"
                    }));

            var footerId = word.AddFooter(
                new(
                    new Paragraph(
                        new Run(new Text("— Confidential —")))));

            word.WriteDocument(
                new(
                    new Body(
                        new Paragraph(
                            new ParagraphProperties(
                                new ParagraphStyleId
                                {
                                    Val = "Heading1"
                                }),
                            new Run(new Text("Quarterly Report"))),
                        new Paragraph(
                            new Run(new Text("Revenue grew 15% year-over-year."))),
                        new SectionProperties(
                            new FooterReference
                            {
                                Type = HeaderFooterValues.Default,
                                Id = footerId
                            }))));
        }

        stream.Position = 0;
        using var doc = WordprocessingDocument.Open(stream, false);
        await Assert.That(doc.MainDocumentPart!.Document!.Body!.InnerText).Contains("Quarterly Report");
        await Assert.That(doc.MainDocumentPart.FooterParts.Count()).IsEqualTo(1);
        await Assert.That(doc.MainDocumentPart.StyleDefinitionsPart).IsNotNull();

        stream.Position = 0;
        await Verify(stream, extension: "docx");
    }

    [Test]
    public void AddStylesAfterDocument_Throws()
    {
        using var stream = new MemoryStream();
        using var word = new StreamingWordDocumentBuilder(stream, leaveOpen: true);
        word.WriteDocument(new(new Body()));

        Assert.ThrowsExactly<InvalidOperationException>(() =>
            word.AddStyles(new()));
    }

    [Test]
    public void DoubleStyles_Throws()
    {
        using var stream = new MemoryStream();
        using var word = new StreamingWordDocumentBuilder(stream, leaveOpen: true);
        word.AddStyles(new());

        Assert.ThrowsExactly<InvalidOperationException>(() =>
            word.AddStyles(new()));
    }

    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task NoDocument_GetsAnEmptyOne(bool async)
    {
        using var stream = new MemoryStream();
        var word = new StreamingWordDocumentBuilder(stream, leaveOpen: true);
        word.AddHeader(new(new Paragraph()));

        if (async)
        {
            await word.DisposeAsync();
        }
        else
        {
            word.Dispose();
        }

        stream.Position = 0;
        using var document = WordprocessingDocument.Open(stream, false);
        await Assert.That(document.MainDocumentPart!.Document!.Body).IsNotNull();
        await Assert.That(document.MainDocumentPart.HeaderParts.Count()).IsEqualTo(1);
    }

    // There is no package left to complete, and trying to would replace the exception.
    [Test]
    public async Task NoDocument_AfterAFailure()
    {
        using var stream = new MemoryStream();

        var exception = await Assert.ThrowsExactlyAsync<ArgumentException>(async () =>
        {
            await using var word = new StreamingWordDocumentBuilder(stream, leaveOpen: true);
            word.AddHeader(new(new Paragraph(new Run(new Text("bad\u0001")))));
        });

        await Assert.That(exception!.Message).Contains("0x01");
    }
}
