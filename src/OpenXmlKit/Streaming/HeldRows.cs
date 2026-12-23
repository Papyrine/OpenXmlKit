using DocumentFormat.OpenXml.Spreadsheet;
using OpenXmlKit.Streaming;
using Row = DocumentFormat.OpenXml.Spreadsheet.Row;

/// <summary>
/// The rows of a worksheet whose start cannot be written yet. They are kept as compressed xml, since
/// the xml of a large worksheet is far larger than the file it ends up as.
/// </summary>
sealed class HeldRows : IDisposable
{
    MemoryStream compressed = new();
    DeflateStream deflate;

    // What the writer has written and the compression has not been given. A little more than the writer
    // writes at once, so that it does not have to grow.
    MemoryStream pending = new(8192);
    XmlWriter writer;

    public HeldRows(WorksheetXml worksheet)
    {
        deflate = new(compressed, CompressionLevel.Fastest, leaveOpen: true);
        writer = XmlWriter.Create(pending, OpenXmlPackageWriter.XmlSettings);

        // Written so that the namespaces are in scope, or every row would declare them, and then
        // dropped. The worksheet has its own.
        worksheet.WriteStartTags(writer);
        CloseStartTag(writer);
        pending.SetLength(0);
    }

    public bool IsEmpty { get; private set; } = true;

    public void Write(Row row)
    {
        IsEmpty = false;
        row.WriteTo(writer);
        Compress();
    }

    /// <summary>
    /// The xml of the rows. None can be added after.
    /// </summary>
    public Stream Read()
    {
        writer.Flush();
        Compress();
        deflate.Dispose();
        compressed.Position = 0;
        return new DeflateStream(compressed, CompressionMode.Decompress);
    }

    public void Dispose() =>
        deflate.Dispose();

    void Compress()
    {
        if (pending.Length > 0)
        {
            pending.WriteTo(deflate);
            pending.SetLength(0);
        }
    }

    /// <summary>
    /// Gets everything written so far out of <paramref name="writer"/>. The <c>&gt;</c> of a start tag
    /// is otherwise kept back until something follows it.
    /// </summary>
    public static void CloseStartTag(XmlWriter writer)
    {
        writer.WriteRaw("");
        writer.Flush();
    }
}
