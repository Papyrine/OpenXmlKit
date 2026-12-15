using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;

namespace OpenXmlKit.Word;

/// <summary>
/// The document-scoped counters and side parts: image relationships, drawing ids, bookmark ids,
/// footnotes, and the document properties.
/// </summary>
/// <remarks>
/// Every one of these is a number that has to be unique across the whole document and has to
/// continue past whatever an opened document already contains. Keeping them here is what stops a
/// second call adding content that silently takes over the first call's ids.
/// </remarks>
public sealed partial class Document
{
    int nextImageIndex;
    uint? lastDrawingId;
    int nextBookmarkId = -1;
    int nextFootnoteId = -1;

    // The body of every footnote added, kept so that a flush reaches it. The content callback is
    // handed the container, and is free to hold on to it or to a paragraph or table it adds there
    // and carry on after AddFootnote returns — formatting set then has to land like anywhere else.
    readonly List<FootnoteBody> footnoteBodies = [];

    /// <summary>
    /// The next free <c>rImage{n}</c> relationship id on the main part.
    /// </summary>
    /// <remarks>
    /// Pinned rather than generated, so the same content produces the same package on every
    /// machine and a byte comparison between two runs stays meaningful. An id the main part
    /// already uses is skipped rather than taken: an opened document, or content another library
    /// appended, can hold <c>rImage1</c> already, and adding a part under an id in use silently
    /// replaces the picture that was there.
    /// </remarks>
    internal string NextImageRelationshipId()
    {
        string id;
        do
        {
            id = "rImage" + (++nextImageIndex).ToString(CultureInfo.InvariantCulture);
        }
        while (IsRelationshipIdInUse(id));

        return id;
    }

    // Every kind of relationship shares the one id space: a part, an external target, a hyperlink
    // and a data part reference.
    bool IsRelationshipIdInUse(string id) =>
        MainPart.Parts.Any(_ => _.RelationshipId == id) ||
        MainPart.ExternalRelationships.Any(_ => _.Id == id) ||
        MainPart.HyperlinkRelationships.Any(_ => _.Id == id) ||
        MainPart.DataPartReferenceRelationships.Any(_ => _.Id == id);

    /// <summary>
    /// Drawing ids have to be unique within the document, and Word treats zero as unset.
    /// </summary>
    /// <remarks>
    /// The first call scans for the largest id already there and continues past it, so an opened
    /// document's pictures, and drawings appended as raw elements before the first picture is
    /// added, keep their ids to themselves.
    /// </remarks>
    internal uint NextDrawingId()
    {
        var next = (lastDrawingId ?? LargestDrawingId()) + 1;
        lastDrawingId = next;
        return next;
    }

    // The id is unique across the document rather than per part, so every part that can hold a
    // drawing is looked at, not just the body.
    uint LargestDrawingId()
    {
        OpenXmlPartRootElement?[] roots =
        [
            MainPart.Document,
            ..MainPart.HeaderParts.Select(_ => _.Header),
            ..MainPart.FooterParts.Select(_ => _.Footer),
            MainPart.FootnotesPart?.Footnotes,
            MainPart.EndnotesPart?.Endnotes,
            MainPart.WordprocessingCommentsPart?.Comments
        ];

        return roots
            .SelectMany(_ => _?.Descendants<DW.DocProperties>() ?? [])
            .Select(_ => _.Id?.Value ?? 0)
            .DefaultIfEmpty(0U)
            .Max();
    }

    internal int NextBookmarkId()
    {
        if (nextBookmarkId < 0)
        {
            nextBookmarkId = MainPart.Document?.Body?
                .Descendants<W.BookmarkStart>()
                .Select(_ =>
                {
                    if (int.TryParse(_.Id?.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var id))
                    {
                        return id;
                    }

                    return 0;
                })
                .DefaultIfEmpty(-1)
                .Max() + 1 ?? 0;
        }

        return nextBookmarkId++;
    }

    /// <summary>
    /// Adds a footnote and returns its id, for the reference mark to point at.
    /// </summary>
    internal int AddFootnote(Action<BlockContainer> content)
    {
        var part = MainPart.FootnotesPart ?? CreateFootnotesPart();
        var footnotes = part.Footnotes!;

        var id = NextFootnoteId(footnotes);
        var footnote = new W.Footnote
        {
            Id = id
        };
        footnotes.AppendChild(footnote);

        Styles.EnsureBuiltIn(BuiltInStyle.FootnoteText);
        var container = new FootnoteBody(footnote, this);
        footnoteBodies.Add(container);
        var paragraph = container.AddParagraph();
        paragraph.Style("FootnoteText");
        // The mark that numbers the note itself, as distinct from the reference in the body text.
        paragraph.AppendElement(
            new W.Run(new W.FootnoteReferenceMark())
            {
                RunProperties = new()
                {
                    RunStyle = new()
                    {
                        Val = "FootnoteReference"
                    }
                }
            });
        paragraph.AddRun(" ");
        content(container);
        return id;
    }

    void FlushFootnotes()
    {
        foreach (var footnoteBody in footnoteBodies)
        {
            footnoteBody.Flush();
        }
    }

    int NextFootnoteId(W.Footnotes footnotes)
    {
        if (nextFootnoteId < 0)
        {
            nextFootnoteId = (int) footnotes
                .Elements<W.Footnote>()
                .Select(_ => _.Id?.Value ?? 0)
                .DefaultIfEmpty(0)
                .Max() + 1;
            if (nextFootnoteId < 1)
            {
                nextFootnoteId = 1;
            }
        }

        return nextFootnoteId++;
    }

    // Word expects the two special notes with ids 0 and -1 to be present; a footnotes part without
    // them opens as a document with a missing separator line.
    FootnotesPart CreateFootnotesPart()
    {
        var part = MainPart.AddNewPart<FootnotesPart>("rFootnotes");
        part.Footnotes = new(
            new W.Footnote(
                new W.Paragraph(
                    new W.Run(new W.SeparatorMark())))
            {
                Type = W.FootnoteEndnoteValues.Separator,
                Id = -1
            },
            new W.Footnote(
                new W.Paragraph(
                    new W.Run(new W.ContinuationSeparatorMark())))
            {
                Type = W.FootnoteEndnoteValues.ContinuationSeparator,
                Id = 0
            });
        return part;
    }

    sealed class FootnoteBody(W.Footnote footnote, Document document) :
        BlockContainer(footnote, document);

    /// <summary>
    /// The document's metadata — title, author, and the rest of what a file's properties dialog
    /// shows.
    /// </summary>
    public DocumentProperties Properties =>
        field ??= new(package);
}
