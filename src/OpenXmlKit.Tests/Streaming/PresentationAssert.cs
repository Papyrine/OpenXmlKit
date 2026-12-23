using DocumentFormat.OpenXml.Presentation;

/// <summary>
/// What PowerPoint needs of a presentation and neither the SDK nor its validator checks. A file
/// that breaks one of these opens in the SDK, and PowerPoint calls it corrupt.
/// </summary>
static class PresentationAssert
{
    public static async Task LinksResolve(Stream stream)
    {
        stream.Position = 0;
        using (var document = PresentationDocument.Open(stream, false))
        {
            var presentation = document.PresentationPart!;
            await Assert.That(presentation.SlideMasterParts).IsNotEmpty();

            foreach (var id in presentation.Presentation!.SlideMasterIdList!.Elements<SlideMasterId>())
            {
                await Assert.That(presentation.GetPartById(id.RelationshipId!)).IsTypeOf<SlideMasterPart>();
            }

            foreach (var master in presentation.SlideMasterParts)
            {
                await Assert.That(master.ThemePart).IsNotNull();

                foreach (var id in master.SlideMaster!.SlideLayoutIdList!.Elements<SlideLayoutId>())
                {
                    var layout = (SlideLayoutPart)master.GetPartById(id.RelationshipId!);
                    await Assert.That(layout.SlideMasterPart).IsSameReferenceAs(master).Because("a layout has to point back at its master");
                }
            }

            foreach (var slide in presentation.SlideParts)
            {
                await Assert.That(slide.SlideLayoutPart).IsNotNull();
            }
        }

        stream.Position = 0;
    }
}
