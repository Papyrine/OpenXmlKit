namespace OpenXmlKit.Word;

/// <summary>
/// A table cell, and the block content it contains.
/// </summary>
public class Cell
{
    readonly W.TableCell element;
    readonly BlockAppender blocks;
    CellFormat? format;
    readonly List<Paragraph> paragraphs = [];
    readonly List<Table> tables = [];

    /// <summary>
    /// A cell with no content and no formatting.
    /// </summary>
    public Cell()
    {
        element = new();
        blocks = new(element, _ => element.AppendChild(_));
    }

    /// <summary>
    /// A cell holding one paragraph of plain text.
    /// </summary>
    public Cell(string? text)
        : this() =>
        AddParagraph(text);

    /// <summary>
    /// The cell formatting, applied when the document is flushed.
    /// </summary>
    public CellFormat Format => format ??= new();

    /// <summary>
    /// Adds a paragraph of plain text and returns it.
    /// </summary>
    public Paragraph AddParagraph(string? text = null)
    {
        var paragraph = new Paragraph(text);
        blocks.Append(paragraph.Element);
        paragraphs.Add(paragraph);
        return paragraph;
    }

    /// <summary>
    /// Adds a paragraph and configures it.
    /// </summary>
    public Cell AddParagraph(Action<Paragraph> configure)
    {
        configure(AddParagraph());
        return this;
    }

    /// <summary>
    /// Adds a paragraph of plain text, optionally with a paragraph style.
    /// </summary>
    public Cell Paragraph(string? text, string? styleId = null)
    {
        var paragraph = AddParagraph(text);
        if (styleId != null)
        {
            paragraph.Style(styleId);
        }

        return this;
    }

    /// <summary>
    /// Nests a table inside the cell.
    /// </summary>
    /// <remarks>
    /// An empty paragraph follows it until something else is added: a paragraph added next takes
    /// its place, while a table added next keeps it, since two tables with nothing between them are
    /// read as one table with all the rows. A cell left ending on the table keeps it too, since a
    /// cell has to end with a paragraph — Word repairs a document where a cell ends on a table, and
    /// repairing changes the layout.
    /// </remarks>
    public Table AddTable()
    {
        var table = new Table();
        blocks.Append(table.Element);
        tables.Add(table);
        return table;
    }

    /// <summary>
    /// Adds a nested table and configures it.
    /// </summary>
    public Cell AddTable(Action<Table> configure)
    {
        configure(AddTable());
        return this;
    }

    /// <summary>
    /// Sets the preferred width. Fluent shorthand for <see cref="Format"/>.
    /// </summary>
    public Cell Width(Width width)
    {
        Format.Width = width;
        return this;
    }

    /// <summary>
    /// Merges this cell with the ones to its right.
    /// </summary>
    public Cell ColumnSpan(int columns)
    {
        Format.ColumnSpan = columns;
        return this;
    }

    /// <summary>
    /// Fills the cell with a colour.
    /// </summary>
    public Cell Background(Color color)
    {
        Format.Shading.BackgroundColor = color;
        return this;
    }

    /// <summary>
    /// Sets where the content sits when the row is taller than it is.
    /// </summary>
    public Cell VerticalAlignment(VerticalAlignment alignment)
    {
        Format.VerticalAlignment = alignment;
        return this;
    }

    /// <summary>
    /// Configures the cell formatting.
    /// </summary>
    public Cell Formatting(Action<CellFormat> configure)
    {
        configure(Format);
        return this;
    }

    /// <summary>
    /// Appends an element this library does not model.
    /// </summary>
    /// <remarks>
    /// A raw <c>w:tbl</c> gets the same empty paragraph after it as a nested <see cref="Table"/>
    /// does, and a raw <c>w:p</c> takes its place the same way, so content handed across the escape
    /// hatch lays out the same as content built here.
    /// </remarks>
    public Cell AppendElement(OpenXmlElement child)
    {
        blocks.Append(child);
        return this;
    }

    /// <summary>
    /// The underlying element, flushed. The escape hatch for anything not modelled here.
    /// </summary>
    public W.TableCell ToOpenXml()
    {
        Flush();
        return element;
    }

    internal W.TableCell Element => element;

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

        // A cell that has said nothing still needs a paragraph in it, and one that ends on a table
        // needs one after it. Neither is valid content, and Word repairs the document rather than
        // rendering it. A table added through this class already has its paragraph; what this
        // catches is content written through Container or the escape hatch.
        if (!element.Elements<W.Paragraph>().Any() ||
            element.LastChild is W.Table)
        {
            element.AppendChild(new W.Paragraph());
        }

        if (format != null)
        {
            element.TableCellProperties = format.ToProperties();
        }
    }

    // The element as it stands, without the trailing-paragraph repair. The cursor builder writes
    // into a cell after opening it, so repairing at that point would leave an empty paragraph
    // sitting above everything it then writes.
    internal W.TableCell Container => element;
}
