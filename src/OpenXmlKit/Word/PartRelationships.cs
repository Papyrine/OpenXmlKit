using A = DocumentFormat.OpenXml.Drawing;

namespace OpenXmlKit.Word;

/// <summary>
/// Keeps the relationships content refers to on the part that content is in.
/// </summary>
/// <remarks>
/// A relationship id means something only against the part that declares it: a picture in a header
/// resolves its <c>r:embed</c> against the header part, not the main one. A picture whose
/// relationship is on the wrong part is a broken image in Word, and nothing fails on the way there.
/// <para>
/// Content built in place registers with its own part from the start, through
/// <see cref="OwnerOf"/>. Content built on its own has no part to register with but the main one:
/// a <see cref="Paragraph"/> or <see cref="Table"/> assembled in a helper and appended later, or
/// elements another library produced, as OpenXmlHtml does. <see cref="MoveInto"/> carries what it
/// refers to across when it lands in a header, footer or note.
/// </para>
/// </remarks>
static class PartRelationships
{
    const string relationshipsNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    /// <summary>
    /// Whether a part already uses an id. Parts, external targets, hyperlinks and data part
    /// references all share the one id space.
    /// </summary>
    internal static bool IsIdInUse(OpenXmlPartContainer container, string id) =>
        container.Parts.Any(_ => _.RelationshipId == id) ||
        container.ExternalRelationships.Any(_ => _.Id == id) ||
        container.HyperlinkRelationships.Any(_ => _.Id == id) ||
        container.DataPartReferenceRelationships.Any(_ => _.Id == id);

    /// <summary>
    /// The part an element is in, or the main part for one that is not in a document yet.
    /// </summary>
    internal static OpenXmlPart OwnerOf(OpenXmlElement element, Document document) =>
        PartLookup.Of(element) ?? document.MainPart;

    /// <summary>
    /// Moves the pictures and links <paramref name="content"/> refers to from the main part into
    /// the part it has just been appended to, where that part does not have them already.
    /// </summary>
    /// <remarks>
    /// Only an id the destination lacks and the main part has is moved: content that already
    /// resolves where it is has nothing wrong with it. The main part keeps its relationship while
    /// anything in the body still refers to it.
    /// </remarks>
    internal static void MoveInto(OpenXmlElement content)
    {
        if (PartLookup.Of(content) is not { } part ||
            part is MainDocumentPart ||
            part.OpenXmlPackage is not WordprocessingDocument { MainDocumentPart: { } main })
        {
            return;
        }

        foreach (var element in content.Descendants().Prepend(content).ToList())
        {
            switch (element)
            {
                case A.Blip { Embed.Value: { } id }:
                    MoveImage(main, part, id);
                    break;
                case W.Hyperlink { Id.Value: { } id }:
                    MoveLink(main, part, id);
                    break;
            }
        }
    }

    static void MoveImage(MainDocumentPart main, OpenXmlPart part, string id)
    {
        if (IsIdInUse(part, id) ||
            !main.TryGetPartById(id, out var found) ||
            found is not ImagePart source)
        {
            return;
        }

        // Within one package the part can simply be related from the destination too, which shares
        // it rather than writing the bytes a second time. The SDK refuses a second relationship to
        // a part the destination already has under another id, and a part from another package
        // has to be copied, so those two still get a copy of their own.
        if (ReferenceEquals(source.OpenXmlPackage, part.OpenXmlPackage) &&
            part.Parts.All(_ => !ReferenceEquals(_.OpenXmlPart, source)))
        {
            part.AddPart(source, id);
        }
        else
        {
            var copy = part.AddNewPart<ImagePart>(source.ContentType, id);
            using var stream = source.GetStream();
            copy.FeedData(stream);
        }

        if (!IsReferenced(main, id))
        {
            main.DeletePart(source);
        }
    }

    static void MoveLink(MainDocumentPart main, OpenXmlPart part, string id)
    {
        if (IsIdInUse(part, id) ||
            main.HyperlinkRelationships.FirstOrDefault(_ => _.Id == id) is not { } source)
        {
            return;
        }

        part.AddHyperlinkRelationship(source.Uri, source.IsExternal, id);

        if (!IsReferenced(main, id))
        {
            main.DeleteReferenceRelationship(source);
        }
    }

    static bool IsReferenced(MainDocumentPart main, string id) =>
        main.Document?
            .Descendants()
            .Any(_ => _.GetAttributes().Any(_ => _.NamespaceUri == relationshipsNamespace && _.Value == id)) == true;
}
