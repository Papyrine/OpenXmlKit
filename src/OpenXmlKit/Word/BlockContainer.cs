namespace OpenXmlKit.Word;

/// <summary>
/// Something that holds block content — paragraphs and tables. The body, a header, a footer, a
/// footnote.
/// </summary>
public abstract class BlockContainer
{
    readonly OpenXmlElement container;

    // Wrappers created through this container, kept so that a flush reaches everything the caller
    // has built. The elements themselves are appended as they are added; what is deferred is only
    // the formatting, which a caller is free to set at any point before the document is saved.
    readonly List<Paragraph> paragraphs = [];
    readonly List<Table> tables = [];

    // Keeps each table apart from whatever follows it. Built over Insert rather than the element,
    // so the body's override still keeps its section properties last; the delegate dispatches to
    // the override, and is not called until the derived constructor has run.
    readonly BlockAppender blocks;

    private protected BlockContainer(OpenXmlElement container, Document? document)
    {
        this.container = container;
        blocks = new(container, Insert);
        Document = document;
    }

    internal Document? Document { get; }

    /// <summary>
    /// Adds a paragraph, optionally holding plain text, and returns it.
    /// </summary>
    public Paragraph AddParagraph(string? text = null)
    {
        var paragraph = new Paragraph(text);
        Append(paragraph);
        return paragraph;
    }

    /// <summary>
    /// Adds an empty table and returns it.
    /// </summary>
    public Table AddTable()
    {
        var table = new Table();
        Append(table);
        return table;
    }

    /// <summary>
    /// Appends a table already built elsewhere.
    /// </summary>
    /// <remarks>
    /// An empty paragraph follows it until something else is appended: a paragraph appended next
    /// takes its place, while a table appended next keeps it, since two tables with nothing between
    /// them are read as one. A container left ending on the table keeps it too.
    /// </remarks>
    public void Append(Table table)
    {
        AppendBlock(table.Element);
        tables.Add(table);
    }

    /// <summary>
    /// Appends a paragraph built elsewhere.
    /// </summary>
    public void Append(Paragraph paragraph)
    {
        AppendBlock(paragraph.Element);
        paragraphs.Add(paragraph);
    }

    /// <summary>
    /// Writes any formatting set on this container's content into the underlying elements.
    /// </summary>
    internal void Flush()
    {
        foreach (var paragraph in paragraphs)
        {
            paragraph.Flush();
        }

        foreach (var table in tables)
        {
            table.Flush();
        }
    }

    /// <summary>
    /// Appends an element this library does not model.
    /// </summary>
    /// <remarks>
    /// A raw <c>w:tbl</c> gets the same empty paragraph after it as a <see cref="Table"/> does, and
    /// a raw <c>w:p</c> takes its place the same way, so content handed across the escape hatch
    /// lays out the same as content built here.
    /// </remarks>
    public void AppendElement(OpenXmlElement child) =>
        AppendBlock(child);

    /// <summary>
    /// Appends block content, keeping a table separated from whatever follows it.
    /// </summary>
    private protected void AppendBlock(OpenXmlElement child) =>
        blocks.Append(child);

    /// <summary>
    /// Where new content goes. The body overrides this to keep its section properties last.
    /// </summary>
    private protected virtual void Insert(OpenXmlElement child) =>
        container.AppendChild(child);
}
