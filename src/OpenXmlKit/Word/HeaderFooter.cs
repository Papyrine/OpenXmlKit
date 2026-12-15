namespace OpenXmlKit.Word;

/// <summary>
/// The content of one header or footer.
/// </summary>
public class HeaderFooter :
    BlockContainer
{
    readonly OpenXmlElement element;

    internal HeaderFooter(W.Header header, Document document)
        : base(header, document) =>
        element = header;

    internal HeaderFooter(W.Footer footer, Document document)
        : base(footer, document) =>
        element = footer;

    // The part's root, without the flush ToOpenXml does first.
    internal OpenXmlElement Element => element;

    /// <summary>
    /// Adds a paragraph of plain text, optionally with a paragraph style.
    /// </summary>
    /// <remarks>
    /// Word's own Header and Footer styles carry the tab stops that centre and right-align the
    /// three usual slots, so naming one is generally better than setting alignment directly.
    /// </remarks>
    public HeaderFooter Paragraph(string? text, string? styleId = null)
    {
        var paragraph = AddParagraph(text);
        if (styleId != null)
        {
            paragraph.Style(styleId);
        }

        return this;
    }

    /// <summary>
    /// Adds a paragraph and configures it.
    /// </summary>
    public HeaderFooter AddParagraph(Action<Paragraph> configure)
    {
        configure(AddParagraph());
        return this;
    }

    /// <summary>
    /// Adds a table and configures it.
    /// </summary>
    public HeaderFooter AddTable(Action<Table> configure)
    {
        configure(AddTable());
        return this;
    }

    /// <summary>
    /// The underlying OpenXML element, with any pending formatting applied.
    /// </summary>
    /// <remarks>
    /// Flushes the whole document rather than just this container, as <see cref="Body.ToOpenXml"/>
    /// does, because the cursor builder may still have a paragraph or a table open in it.
    /// </remarks>
    public OpenXmlElement ToOpenXml()
    {
        Document?.Flush();
        return element;
    }
}
