using OpenXmlKit.Word;

public class ContentTests
{
    [Test]
    public async Task ImageIsSizedFromItsOwnHeader()
    {
        var png = SamplePng.Create(192, 96);

        using var document = Document.Create();
        document.Body.AddParagraph().AddImage(document, png);

        var xml = DocumentAssert.MainPartXml(document);
        DocumentAssert.IsValid(document);

        // 192 pixels at 96 DPI is two inches, and an inch is 914400 EMU.
        await Assert.That(xml).Contains("cx=\"1828800\"");
        await Assert.That(xml).Contains("cy=\"914400\"");
    }

    [Test]
    public async Task ImageGivenOneDimensionKeepsItsAspectRatio()
    {
        var png = SamplePng.Create(200, 100);

        using var document = Document.Create();
        document.Body.AddParagraph().AddImage(document, png, width: Length.FromInches(1));

        DocumentAssert.IsValid(document);
        var xml = DocumentAssert.MainPartXml(document);

        await Assert.That(xml).Contains("cx=\"914400\"");
        await Assert.That(xml).Contains("cy=\"457200\"");
    }

    [Test]
    public async Task FloatedImageIsAnchoredAndWrapped()
    {
        var png = SamplePng.Create(64, 64);

        using var document = Document.Create();
        document.Body.AddParagraph()
            .AddImage(document, png, wrap: ImageWrap.Right, description: "A chart");

        var xml = DocumentAssert.MainPartXml(document);
        DocumentAssert.IsValid(document);

        await Assert.That(xml).Contains("<wp:anchor");
        await Assert.That(xml).Contains("<wp:wrapSquare");
        // Alternative text is what a screen reader announces, so it has to reach the file.
        await Assert.That(xml).Contains("descr=\"A chart\"");
    }

    [Test]
    public async Task ImagesGetDistinctRelationshipsAndIds()
    {
        using var document = Document.Create();
        var paragraph = document.Body.AddParagraph();
        paragraph.AddImage(document, SamplePng.Create(10, 10));
        paragraph.AddImage(document, SamplePng.Create(20, 20));

        DocumentAssert.IsValid(document);
        var xml = DocumentAssert.MainPartXml(document);

        await Assert.That(xml).Contains("r:embed=\"rImage1\"");
        await Assert.That(xml).Contains("r:embed=\"rImage2\"");
        // A drawing id of zero reads as unset, and two drawings sharing one id is a repair prompt.
        await Assert.That(xml).Contains("id=\"1\"");
        await Assert.That(xml).Contains("id=\"2\"");
    }

    [Test]
    public async Task ExternalLinkGetsARelationshipAndTheHyperlinkStyle()
    {
        using var document = Document.Create();
        document.Body.AddParagraph()
            .AddLink(document, "https://example.org/report", "the report");

        var xml = DocumentAssert.MainPartXml(document);
        var styles = DocumentAssert.PartXml(document, "styles");
        DocumentAssert.IsValid(document);

        await Assert.That(xml).Contains("<w:hyperlink");
        // Without the style definition the link renders as ordinary text and only reveals itself
        // on hover, which reads as a bug rather than as a plain-text choice.
        await Assert.That(styles).Contains("w:styleId=\"Hyperlink\"");
        await Assert.That(xml).Contains("<w:rStyle w:val=\"Hyperlink\" />");
    }

    [Test]
    public async Task BookmarkAndAnchorLinkPointAtEachOther()
    {
        using var document = Document.Create();
        document.Body.AddParagraph()
            .AddAnchorLink(document, "du3", "Jump to the third update");
        document.Body.AddParagraph()
            .AddBookmark(document, "du3", _ => _.Append("The third update"));

        var xml = DocumentAssert.MainPartXml(document);
        DocumentAssert.IsValid(document);

        await Assert.That(xml).Contains("w:anchor=\"du3\"");
        await Assert.That(xml).Contains("<w:bookmarkStart");
        await Assert.That(xml).Contains("<w:bookmarkEnd");
    }

    [Test]
    [Arguments("Delivery of the new hospital", "Delivery_of_the_new_hospital")]
    [Arguments("  spaces  and---dashes  ", "spaces_and_dashes")]
    [Arguments("3 tunnels & 2 bridges", "tunnels_2_bridges")]
    [Arguments("!!!", "bookmark")]
    public async Task BookmarkNamesAreSanitisedToWhatWordAccepts(string input, string expected)
    {
        var sanitised = Bookmarks.Sanitise(input);

        await Assert.That(sanitised).IsEqualTo(expected);
        await Assert.That(Bookmarks.IsValid(sanitised)).IsTrue();
    }

    [Test]
    public async Task LongBookmarkNamesAreTruncatedToTheLimit()
    {
        var sanitised = Bookmarks.Sanitise(new('a', 100));

        // Word drops a bookmark whose name breaks its rules rather than reporting it, and every
        // cross-reference to it then renders as an error in the reader's copy.
        await Assert.That(sanitised).Length().IsEqualTo(Bookmarks.MaxLength);
        await Assert.That(Bookmarks.IsValid(sanitised)).IsTrue();
    }

    [Test]
    public async Task FieldsCarryACachedValueSoWordDoesNotPrompt()
    {
        using var document = Document.Create();
        document.Body.AddParagraph()
            .Append("Page ")
            .AddPageNumber();
        document.Body.AddParagraph()
            .AddPageReference("du3", "7");

        var xml = DocumentAssert.MainPartXml(document);
        DocumentAssert.IsValid(document);

        await Assert.That(xml).Contains("PAGEREF du3");
        // The computed text, so the document opens finished rather than asking the reader for
        // permission to update fields and showing a placeholder until they agree.
        await Assert.That(xml).Contains(">7</w:t>");
    }

    [Test]
    public async Task FootnotesGetTheirOwnPartAndNumbering()
    {
        using var document = Document.Create();
        document.Body.AddParagraph()
            .Append("Delivered on time")
            .AddFootnote(document, _ => _.AddParagraph("Against the revised schedule."));

        DocumentAssert.IsValid(document);
        var xml = DocumentAssert.MainPartXml(document);

        await Assert.That(xml).Contains("<w:footnoteReference");
    }

    [Test]
    public async Task DocumentPropertiesRoundTrip()
    {
        using var document = Document.Create();
        document.Properties.Title = "Stocktake delivery update";
        document.Properties.Creator = "CompassManager";
        document.Properties.SetCustom("Classification", "OFFICIAL");
        document.Body.Paragraph("Body.");

        DocumentAssert.IsValid(document);

        using var reopened = DocumentAssert.Read(document);
        await Assert.That(reopened.Properties.Title).IsEqualTo("Stocktake delivery update");
        await Assert.That(reopened.Properties.GetCustom("Classification")).IsEqualTo("OFFICIAL");
    }

    [Test]
    public async Task CustomPropertyIdsStayUniqueAfterOneIsRemoved()
    {
        using var document = Document.Create();
        document.Properties.SetCustom("First", "1");
        document.Properties.SetCustom("Second", "2");
        document.Properties.SetCustom("Third", "3");

        var properties = document.Package.CustomFilePropertiesPart!.Properties!;
        properties.Elements<DocumentFormat.OpenXml.CustomProperties.CustomDocumentProperty>()
            .Single(_ => _.Name?.Value == "Second")
            .Remove();

        document.Properties.SetCustom("Fourth", "4");

        var ids = properties.Elements<DocumentFormat.OpenXml.CustomProperties.CustomDocumentProperty>()
            .Select(_ => _.PropertyId?.Value)
            .ToList();
        await Assert.That(ids).IsEquivalentTo(new int?[] { 2, 4, 5 }, CollectionOrdering.Matching);
    }

    [Test]
    public async Task ImageInfoReadsEachSupportedFormat()
    {
        await Assert.That(ImageInfo.Read(SamplePng.Create(3, 7)).WidthPixels).IsEqualTo(3);
        await Assert.That(ImageInfo.Read(SamplePng.Create(3, 7)).HeightPixels).IsEqualTo(7);
        await Assert.That(ImageInfo.Read(SamplePng.Create(3, 7)).Format).IsEqualTo(ImageFormat.Png);
    }

    [Test]
    public void UnreadableImageWithoutASizeIsRefusedRatherThanGuessed()
    {
        using var document = Document.Create();
        var paragraph = document.Body.AddParagraph();

        // Better than defaulting to an arbitrary size: a picture silently drawn at the wrong scale
        // is harder to notice than a call that would not compile a document at all.
        Assert.ThrowsExactly<NotSupportedException>(
            () => paragraph.AddImage(document, [1, 2, 3, 4, 5, 6, 7, 8]));
    }
}
