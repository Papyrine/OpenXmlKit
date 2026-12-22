using OpenXmlKit.Word;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;

/// <summary>
/// Image relationship ids and drawing ids have to continue past whatever the document already
/// holds — an opened document's pictures, or ones another library such as OpenXmlHtml appended as
/// raw elements. Both counters used to start from zero, so the first picture added took
/// <c>rImage1</c> and silently replaced the part already there under it.
/// </summary>
public class ImageIdTests
{
    [Test]
    public async Task AnImageAlreadyUnderTheNextIdIsNotReplaced()
    {
        var existing = SamplePng.Create(10, 10);
        var added = SamplePng.Create(20, 20);

        using var document = Document.Create();
        // What OpenXmlHtml leaves behind: a part under the id this library would pick next, and a
        // drawing pointing at it.
        AddImagePart(document.MainPart, "rImage1", existing);
        document.Body.AddParagraph().AppendElement(new W.Run(ForeignDrawing(1)));

        document.Body.AddParagraph().AddImage(document, added);

        var bytes = DocumentAssert.IsValid(document);
        await Assert.That(ImagePartIds(bytes)).IsEquivalentTo(["rImage1", "rImage2"], CollectionOrdering.Matching);

        // Each drawing still points at its own picture.
        using var read = DocumentView.Open(bytes);
        var images = read.Body.Paragraphs
            .SelectMany(_ => _.Images)
            .Select(_ => _.GetBytes()!)
            .ToList();
        await Assert.That(images).IsEquivalentTo([existing, added], CollectionOrdering.Matching);
        await Assert.That(DrawingIds(bytes)).IsEquivalentTo([1U, 2U], CollectionOrdering.Matching);
    }

    [Test]
    public async Task AnIdHeldByAnotherKindOfRelationshipIsSkipped()
    {
        using var document = Document.Create();
        // Parts, hyperlinks and external targets share one id space on the main part.
        document.MainPart.AddHyperlinkRelationship(new("https://example.org"), true, "rImage1");
        document.MainPart.AddExternalRelationship(
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/attachedTemplate",
            new("file:///template.dotx"),
            "rImage2");

        document.Body.AddParagraph().AddImage(document, SamplePng.Create(10, 10));

        var bytes = DocumentAssert.IsValid(document);
        await Assert.That(ImagePartIds(bytes)).IsEquivalentTo(["rImage3"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task OpenForAppendAddsBesideTheImagesAlreadyThere()
    {
        var first = SamplePng.Create(10, 10);
        var second = SamplePng.Create(20, 20);
        var third = SamplePng.Create(30, 30);

        byte[] source;
        using (var original = Document.Create())
        {
            var paragraph = original.Body.AddParagraph();
            paragraph.AddImage(original, first);
            paragraph.AddImage(original, second);
            source = original.ToArray();
        }

        using var document = Document.OpenForAppend(source);
        document.Body.AddParagraph().AddImage(document, third);

        var bytes = DocumentAssert.IsValid(document);
        await Assert.That(ImagePartIds(bytes)).IsEquivalentTo(["rImage1", "rImage2", "rImage3"], CollectionOrdering.Matching);

        using var read = DocumentView.Open(bytes);
        var images = read.Body.Paragraphs
            .SelectMany(_ => _.Images)
            .Select(_ => _.GetBytes()!)
            .ToList();
        await Assert.That(images).IsEquivalentTo([first, second, third], CollectionOrdering.Matching);
        await Assert.That(DrawingIds(bytes)).IsEquivalentTo([1U, 2U, 3U], CollectionOrdering.Matching);
    }

    [Test]
    public async Task DrawingIdsContinuePastEveryPartThatHoldsOne()
    {
        var png = SamplePng.Create(10, 10);

        using var document = Document.Create();

        // The largest id is in the header, not the body, so a scan of the body alone would reuse it.
        document.Body.AddParagraph().AppendElement(new W.Run(ForeignDrawing(1)));
        AddImagePart(document.MainPart, "rImage1", png);

        document.Body.Section.AddHeader()
            .AddParagraph(_ => _.AppendElement(new W.Run(ForeignDrawing(7))));
        AddImagePart(document.MainPart.HeaderParts.Single(), "rImage1", png);

        document.Body.AddParagraph("Noted.")
            .AddFootnote(document, _ => _.AddParagraph().AppendElement(new W.Run(ForeignDrawing(4))));
        AddImagePart(document.MainPart.FootnotesPart!, "rImage1", png);

        var paragraph = document.Body.AddParagraph();
        paragraph.AddImage(document, png);
        paragraph.AddImage(document, png);

        var bytes = DocumentAssert.IsValid(document);
        await Assert.That(DrawingIds(bytes)).IsEquivalentTo(new uint[] { 1, 4, 7, 8, 9 });
    }

    // A picture's drawing as another library would write it: built by this one in a document of
    // its own, so it is a real one, with its id set to whatever the test needs. It points at
    // rImage1, which the test adds to the part the drawing lands in.
    static W.Drawing ForeignDrawing(uint id)
    {
        using var source = Document.Create();
        source.Body.AddParagraph().AddImage(source, SamplePng.Create(10, 10));
        var drawing = (W.Drawing) source.MainPart.Document!
            .Descendants<W.Drawing>()
            .Single()
            .CloneNode(true);
        drawing.Descendants<DW.DocProperties>().Single().Id = id;
        return drawing;
    }

    static void AddImagePart(OpenXmlPartContainer container, string id, byte[] png)
    {
        var part = container switch
        {
            MainDocumentPart main => main.AddImagePart(ImagePartType.Png, id),
            HeaderPart header => header.AddImagePart(ImagePartType.Png, id),
            FootnotesPart footnotes => footnotes.AddImagePart(ImagePartType.Png, id),
            _ => throw new ArgumentOutOfRangeException(nameof(container))
        };
        using var stream = new MemoryStream(png);
        part.FeedData(stream);
    }

    static List<string> ImagePartIds(byte[] bytes)
    {
        using var stream = new MemoryStream(bytes);
        using var package = WordprocessingDocument.Open(stream, false);
        var main = package.MainDocumentPart!;
        return main.ImageParts
            .Select(main.GetIdOfPart)
            .Order(StringComparer.Ordinal)
            .ToList();
    }

    // Every drawing id in the package, in document order within each part.
    static List<uint> DrawingIds(byte[] bytes)
    {
        using var stream = new MemoryStream(bytes);
        using var package = WordprocessingDocument.Open(stream, false);
        var main = package.MainDocumentPart!;
        OpenXmlPartRootElement?[] roots =
        [
            main.Document,
            ..main.HeaderParts.Select(_ => _.Header),
            ..main.FooterParts.Select(_ => _.Footer),
            main.FootnotesPart?.Footnotes
        ];
        return roots
            .SelectMany(_ => _?.Descendants<DW.DocProperties>() ?? [])
            .Select(_ => _.Id!.Value)
            .ToList();
    }
}
