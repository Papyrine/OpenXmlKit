using DocumentFormat.OpenXml.Spreadsheet;

/// <summary>
/// Writes a worksheet in two halves, so that rows can go between them without being part of its tree.
/// </summary>
/// <remarks>
/// The SDK writes an element and everything under it. <c>OpenXmlWriter</c> does take a start element
/// on its own, but leaves out its namespace declarations and <c>mc:Ignorable</c>.
/// </remarks>
sealed class WorksheetXml
{
    List<OpenXmlElement> before;
    List<OpenXmlElement> after;
    Worksheet worksheet;
    SheetData sheetData;

    public WorksheetXml(Worksheet worksheet)
    {
        this.worksheet = worksheet;

        var children = worksheet.ChildElements.ToList();
        var index = children.FindIndex(_ => _ is SheetData);
        if (index >= 0)
        {
            before = children[..index];
            sheetData = (SheetData) children[index];
            after = children[(index + 1)..];
            return;
        }

        index = children.FindLastIndex(GoesBeforeRows) + 1;
        before = children[..index];
        sheetData = new();
        after = children[index..];
    }

    // The part of CT_Worksheet that comes before sheetData. Everything else in it comes after.
    static bool GoesBeforeRows(OpenXmlElement element) =>
        element is SheetProperties or SheetDimension or SheetViews or SheetFormatProperties or Columns;

    /// <summary>
    /// Everything up to where the rows go, including any rows the worksheet already has.
    /// </summary>
    public void WriteStart(XmlWriter writer)
    {
        WriteStart(writer, worksheet);
        WriteAll(writer, before);
        WriteStart(writer, sheetData);
        WriteAll(writer, sheetData.ChildElements);
    }

    /// <summary>
    /// Everything after the rows.
    /// </summary>
    public void WriteEnd(XmlWriter writer)
    {
        writer.WriteEndElement();
        WriteAll(writer, after);
        writer.WriteEndElement();
    }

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
