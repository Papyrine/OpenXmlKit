using DocumentFormat.OpenXml.Spreadsheet;

/// <summary>
/// Writes a worksheet in two halves, so that rows can go between them without being part of its tree.
/// </summary>
/// <remarks>
/// The SDK writes an element and everything under it. <c>OpenXmlWriter</c> does take a start element
/// on its own, but leaves out its namespace declarations and <c>mc:Ignorable</c>.
/// </remarks>
sealed class WorksheetXml(Worksheet worksheet)
{
    // What went ahead of the rows when they were started, to tell whether it has changed since.
    string? head;
    int rowCount;

    /// <summary>
    /// Everything up to where the rows go, other than any the worksheet already has.
    /// </summary>
    public void WriteStart(XmlWriter writer)
    {
        head = ReadHead();
        rowCount = ExistingRows.Count;
        WriteHead(writer);
    }

    /// <summary>
    /// The rows the worksheet already has, which go before any others.
    /// </summary>
    public OpenXmlElementList ExistingRows => Split().Rows.ChildElements;

    public void WriteExistingRows(XmlWriter writer) =>
        WriteAll(writer, ExistingRows);

    /// <summary>
    /// Everything after the rows. It is looked at now rather than at the start, since what goes here,
    /// such as merged cells, is often known only from the rows.
    /// </summary>
    /// <exception cref="InvalidOperationException">
    /// Something ahead of the rows has changed since it was written.
    /// </exception>
    public void WriteEnd(XmlWriter writer)
    {
        if (ReadHead() != head ||
            ExistingRows.Count != rowCount)
        {
            throw new InvalidOperationException("The worksheet was changed in a place that had already been written. What comes before the rows, such as the column widths, and any rows of the worksheet's own have to be in place before the first row is written. To work them out from the rows, use StreamingSpreadsheetDocument.StartWorksheet with holdRows.");
        }

        writer.WriteEndElement();
        WriteAll(writer, Split().After);
        writer.WriteEndElement();
    }

    /// <summary>
    /// Only the start tags around the rows, to give rows that are written elsewhere the namespaces
    /// they will have here.
    /// </summary>
    public void WriteStartTags(XmlWriter writer)
    {
        WriteStart(writer, worksheet);
        WriteStart(writer, Split().Rows);
    }

    void WriteHead(XmlWriter writer)
    {
        var (before, rows, _) = Split();
        WriteStart(writer, worksheet);
        WriteAll(writer, before);
        WriteStart(writer, rows);
    }

    // Only compared with itself, so it need not be xml. OuterXml creates a writer for each element it is
    // asked for, which is a noticeable part of what saving a small workbook allocates.
    string ReadHead()
    {
        var builder = new StringBuilder();
        foreach (var (prefix, uri) in worksheet.NamespaceDeclarations)
        {
            builder.Append(prefix).Append('=').Append(uri).Append('\n');
        }

        AppendAttributes(builder, worksheet);
        foreach (var element in Split().Before)
        {
            Append(builder, element);
        }

        return builder.ToString();
    }

    static void Append(StringBuilder builder, OpenXmlElement element)
    {
        builder.Append('<').Append(element.LocalName);
        AppendAttributes(builder, element);
        if (element.HasChildren)
        {
            foreach (var child in element.ChildElements)
            {
                Append(builder, child);
            }
        }
        else
        {
            builder.Append(element.InnerText);
        }

        builder.Append('>');
    }

    static void AppendAttributes(StringBuilder builder, OpenXmlElement element)
    {
        foreach (var attribute in element.GetAttributes())
        {
            builder.Append(' ').Append(attribute.NamespaceUri).Append(attribute.LocalName).Append('=').Append(attribute.Value);
        }
    }

    (List<OpenXmlElement> Before, SheetData Rows, List<OpenXmlElement> After) Split()
    {
        var children = worksheet.ChildElements.ToList();
        var index = children.FindIndex(_ => _ is SheetData);
        if (index >= 0)
        {
            return (children[..index], (SheetData) children[index], children[(index + 1)..]);
        }

        index = children.FindLastIndex(GoesBeforeRows) + 1;
        return (children[..index], new(), children[index..]);
    }

    // The part of CT_Worksheet that comes before sheetData. Everything else in it comes after.
    static bool GoesBeforeRows(OpenXmlElement element) =>
        element is SheetProperties or SheetDimension or SheetViews or SheetFormatProperties or Columns;

    static void WriteAll(XmlWriter writer, IEnumerable<OpenXmlElement> elements)
    {
        foreach (var element in elements)
        {
            element.WriteTo(writer);
        }
    }

    static void WriteStart(XmlWriter writer, OpenXmlElement element)
    {
        writer.WriteStartElement(element.Prefix, element.LocalName, element.NamespaceUri);

        foreach (var (prefix, uri) in element.NamespaceDeclarations)
        {
            writer.WriteAttributeString("xmlns", prefix, null, uri);
        }

        // Has mc:Ignorable and the other markup compatibility attributes in it.
        foreach (var attribute in element.GetAttributes())
        {
            writer.WriteAttributeString(attribute.Prefix, attribute.LocalName, attribute.NamespaceUri, attribute.Value);
        }
    }
}
