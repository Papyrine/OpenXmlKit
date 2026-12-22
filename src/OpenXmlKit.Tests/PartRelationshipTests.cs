using OpenXmlKit.Word;

/// <summary>
/// A relationship id resolves against the part that declares it, so a picture or a link in a
/// header, footer or footnote needs its relationship on that part. Both used to be registered on
/// the main part wherever the paragraph was, which left the header's drawing pointing at nothing:
/// a broken image in Word, with nothing failing on the way.
/// </summary>
public class PartRelationshipTests
{
    const string url = "https://example.org/report";

    [Test]
    public async Task PicturesAndLinksBuiltInPlaceAreRelatedFromTheirOwnPart()
    {
        var header = SamplePng.Create(10, 10);
        var footer = SamplePng.Create(20, 20);
        var footnote = SamplePng.Create(30, 30);
        var cell = SamplePng.Create(40, 40);

        using var document = Document.Create();
        var section = document.Body.Section;
        section.AddHeader()
            .AddParagraph(_ => PictureAndLink(_, document, header))
            .AddTable(_ => _.AddRow(_ => _.AddCell(_ => _.AddParagraph().AddImage(document, cell))));
        section.AddFooter()
            .AddParagraph(_ => PictureAndLink(_, document, footer));
        document.Body.AddParagraph("Noted.")
            .AddFootnote(document, _ => PictureAndLink(_.AddParagraph(), document, footnote));

        var bytes = DocumentAssert.IsValid(document);

        using (var stream = new MemoryStream(bytes))
        using (var package = WordprocessingDocument.Open(stream, false))
        {
            var main = package.MainDocumentPart!;
            await Assert.That(main.ImageParts).IsEmpty();
            await Assert.That(main.HyperlinkRelationships).IsEmpty();
            await Assert.That(main.HeaderParts.Single().ImageParts.Count()).IsEqualTo(2);
            await Assert.That(main.FooterParts.Single().ImageParts.Count()).IsEqualTo(1);
            await Assert.That(main.FootnotesPart!.ImageParts.Count()).IsEqualTo(1);
        }

        // The read side resolves against the part the content is in, so this is the check that
        // each picture and link reaches what it points at.
        using var read = DocumentView.Open(bytes);
        await Assert.That(ImagesByContainer(read)).IsEquivalentTo([header, cell, footer, footnote], CollectionOrdering.Matching);
        await Assert.That(UrlsByContainer(read)).IsEquivalentTo([url, url, url], CollectionOrdering.Matching);
    }

    [Test]
    public async Task AParagraphBuiltOnItsOwnTakesItsPictureAndLinkIntoTheHeader()
    {
        var png = SamplePng.Create(10, 10);

        using var document = Document.Create();
        // Not in a document yet, so all it can register with is the main part.
        var paragraph = new Paragraph();
        PictureAndLink(paragraph, document, png);
        document.Body.Section.AddHeader().Append(paragraph);

        var bytes = DocumentAssert.IsValid(document);

        using (var stream = new MemoryStream(bytes))
        using (var package = WordprocessingDocument.Open(stream, false))
        {
            // Moved rather than copied: nothing in the body refers to either.
            var main = package.MainDocumentPart!;
            await Assert.That(main.ImageParts).IsEmpty();
            await Assert.That(main.HyperlinkRelationships).IsEmpty();
        }

        using var read = DocumentView.Open(bytes);
        await Assert.That(ImagesByContainer(read)).IsEquivalentTo([png], CollectionOrdering.Matching);
        await Assert.That(UrlsByContainer(read)).IsEquivalentTo([url], CollectionOrdering.Matching);
    }

    [Test]
    public async Task ATableBuiltOnItsOwnTakesItsPicturesIntoTheFooter()
    {
        var png = SamplePng.Create(10, 10);

        using var document = Document.Create();
        var table = new Table();
        table.AddRow(_ => _.AddCell(_ => _.AddParagraph().AddImage(document, png)));
        document.Body.Section.AddFooter().Append(table);

        var bytes = DocumentAssert.IsValid(document);

        using var read = DocumentView.Open(bytes);
        await Assert.That(ImagesByContainer(read)).IsEquivalentTo([png], CollectionOrdering.Matching);
    }

    [Test]
    public async Task ContentFromAnotherLibraryKeepsAPictureTheBodyStillUses()
    {
        var png = SamplePng.Create(10, 10);

        using var document = Document.Create();
        // What OpenXmlHtml produces: drawings whose part it added to the main part. The body
        // keeps one, and the same markup lands in the header too.
        var body = document.Body.AddParagraph();
        body.AddImage(document, png);
        var drawing = (W.Drawing) body.ToOpenXml().Descendants<W.Drawing>().Single().CloneNode(true);
        document.Body.Section.AddHeader().AppendElement(new W.Paragraph(new W.Run(drawing)));

        var bytes = DocumentAssert.IsValid(document);

        using (var stream = new MemoryStream(bytes))
        using (var package = WordprocessingDocument.Open(stream, false))
        {
            var main = package.MainDocumentPart!;
            await Assert.That(main.ImageParts.Count()).IsEqualTo(1);
            await Assert.That(main.HeaderParts.Single().ImageParts.Count()).IsEqualTo(1);
        }

        using var read = DocumentView.Open(bytes);
        await Assert.That(ImagesByContainer(read)).IsEquivalentTo([png, png], CollectionOrdering.Matching);
    }

    [Test]
    public async Task APictureTheBodyStillUsesIsSharedWithTheHeaderRatherThanCopied()
    {
        var png = SamplePng.Create(10, 10);

        using var document = Document.Create();
        var body = document.Body.AddParagraph();
        body.AddImage(document, png);
        var drawing = (W.Drawing) body.ToOpenXml().Descendants<W.Drawing>().Single().CloneNode(true);
        document.Body.Section.AddHeader().AppendElement(new W.Paragraph(new W.Run(drawing)));

        var bytes = DocumentAssert.IsValid(document);

        using (var stream = new MemoryStream(bytes))
        using (var package = WordprocessingDocument.Open(stream, false))
        {
            // One image part in the package, related from both the main part and the header.
            var main = package.MainDocumentPart!;
            var fromMain = main.ImageParts.Single();
            var fromHeader = main.HeaderParts.Single().ImageParts.Single();
            await Assert.That(fromHeader.Uri).IsEqualTo(fromMain.Uri);
            await Assert.That(package.GetAllParts().OfType<ImagePart>().Count()).IsEqualTo(1);
        }

        using var read = DocumentView.Open(bytes);
        await Assert.That(ImagesByContainer(read)).IsEquivalentTo([png, png], CollectionOrdering.Matching);
    }

    static void PictureAndLink(Paragraph paragraph, Document document, byte[] png)
    {
        paragraph.AddImage(document, png);
        paragraph.AddLink(document, url, "link");
    }

    // Body first, then headers, footers and footnotes, as DocumentView.Containers lists them.
    static List<byte[]> ImagesByContainer(DocumentView read) =>
        read.Containers
            .SelectMany(_ => _.Value.AllParagraphs)
            .SelectMany(_ => _.Images)
            .Select(_ => _.GetBytes()!)
            .ToList();

    static List<string> UrlsByContainer(DocumentView read) =>
        read.Containers
            .SelectMany(_ => _.Value.AllParagraphs)
            .SelectMany(_ => _.Hyperlinks)
            .Select(_ => _.Url!)
            .ToList();
}
