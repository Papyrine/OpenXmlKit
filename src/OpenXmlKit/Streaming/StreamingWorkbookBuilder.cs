using System.Buffers;
using DocumentFormat.OpenXml.Spreadsheet;

namespace OpenXmlKit.Streaming;

/// <summary>
/// Higher-level builder on top of <see cref="OpenXmlPackageWriter"/> for producing
/// <c>.xlsx</c> workbooks without hand-managing worksheet URIs, relationship ids,
/// or the final <c>xl/workbook.xml</c> part. Add worksheets one at a time; the
/// builder writes <c>xl/workbook.xml</c> with all the relationships wired up
/// during <see cref="Finish"/>/<see cref="Dispose"/>/<see cref="DisposeAsync"/>.
/// </summary>
/// <remarks>
/// Worksheets are streamed directly to the target when you add them. The only
/// thing held in memory between <see cref="AddWorksheet"/> calls is a small list
/// of <c>(name, uri, relationship id)</c> tuples — one per worksheet — so the
/// builder inherits the streaming behaviour of <see cref="OpenXmlPackageWriter"/>.
/// <para>
/// Excel does not open a workbook with no worksheets, so one that is finished without any gets a
/// single empty worksheet.
/// </para>
/// </remarks>
/// <inheritdoc cref="OpenXmlPackageWriter(Stream, bool, int, CompressionLevel)"/>
public sealed class StreamingWorkbookBuilder(
    Stream stream,
    bool leaveOpen = false,
    int bufferSize = OpenXmlPackageWriter.DefaultBufferSize,
    CompressionLevel compressionLevel = CompressionLevel.Optimal) :
    IAsyncDisposable,
    IDisposable
{
    const string worksheetRelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet";
    const string worksheetContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";
    const string workbookContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";

    OpenXmlPackageWriter writer = StreamingDocument.CreateSpreadsheet(stream, leaveOpen, bufferSize, compressionLevel);
    List<(string Name, string Target, string RelationshipId)> worksheets = [];
    HashSet<string> names = new(StringComparer.OrdinalIgnoreCase);
    bool finished;

    static SearchValues<char> refusedInNames = SearchValues.Create(@":\/?*[]");

    /// <summary>
    /// Writes a worksheet part to the package and records it for inclusion in
    /// the final <c>xl/workbook.xml</c>. Worksheets appear in the workbook's
    /// <c>Sheets</c> list in the order they were added.
    /// </summary>
    /// <param name="name">
    /// User-visible sheet name shown in the workbook tab. It has to be one Excel accepts: 1 to 31
    /// characters, different from the other names by more than case, without any of
    /// <c>: \ / ? * [ ]</c>, and not starting or ending with an apostrophe.
    /// </param>
    /// <param name="worksheet">Worksheet content (the DOM element you would otherwise assign to <c>WorksheetPart.Worksheet</c>).</param>
    /// <exception cref="ArgumentException">Excel would not open a workbook with this name in it.</exception>
    public void AddWorksheet(string name, Worksheet worksheet)
    {
        ThrowIfFinished();
        AddName(name);

        var index = worksheets.Count + 1;
        var fileName = "sheet" + index.ToString(CultureInfo.InvariantCulture) + ".xml";
        var partUri = "/xl/worksheets/" + fileName;
        var relationshipId = "rId" + index.ToString(CultureInfo.InvariantCulture);

        writer.WritePart(
            new(partUri, UriKind.Relative),
            worksheetContentType,
            worksheet);

        worksheets.Add((name, "worksheets/" + fileName, relationshipId));
    }

    /// <summary>
    /// Writes a worksheet part as <see cref="AddWorksheet"/> does, without writing to the target
    /// synchronously. Use it for a target that allows no synchronous writes, such as an ASP.NET
    /// Core response body.
    /// </summary>
    /// <inheritdoc cref="OpenXmlPackageWriter.WritePartAsync" path="/remarks"/>
    public Task AddWorksheetAsync(string name, Worksheet worksheet, Cancel cancel = default) =>
        writer.WriteAsync(() => AddWorksheet(name, worksheet), cancel);

    /// <summary>
    /// Writes <c>xl/workbook.xml</c> referencing every worksheet that was added.
    /// Called automatically by <see cref="Dispose"/>/<see cref="DisposeAsync"/>;
    /// no further <see cref="AddWorksheet"/> calls are allowed after this.
    /// </summary>
    void Finish()
    {
        if (finished ||
            writer.HasFailed)
        {
            return;
        }

        if (worksheets.Count == 0)
        {
            AddWorksheet("Sheet1", new(new SheetData()));
        }

        finished = true;

        var sheetsElement = new Sheets();
        var relationships = new List<PartRelationship>(worksheets.Count);

        for (var i = 0; i < worksheets.Count; i++)
        {
            var (name, target, relationshipId) = worksheets[i];
            sheetsElement.AppendChild(
                new Sheet
                {
                    Name = name,
                    SheetId = (uint) (i + 1),
                    Id = relationshipId
                });
            relationships.Add(
                new(
                    new(target, UriKind.Relative),
                    worksheetRelationshipType,
                    id: relationshipId));
        }

        writer.WritePart(
            StreamingDocument.SpreadsheetWorkbookUri,
            workbookContentType,
            new Workbook(sheetsElement),
            relationships);
    }

    /// <summary>
    /// Writes <c>xl/workbook.xml</c> and finalizes the package.
    /// </summary>
    public void Dispose()
    {
        try
        {
            Finish();
        }
        finally
        {
            writer.Dispose();
        }
    }

    /// <summary>
    /// Writes <c>xl/workbook.xml</c> and finalizes the package, without writing to the target synchronously.
    /// </summary>
    public async ValueTask DisposeAsync()
    {
        try
        {
            await writer.WriteAsync(Finish, Cancel.None);
        }
        finally
        {
            await writer.DisposeAsync();
        }
    }

    // All Excel says about any of these is that the file is corrupt, by which time there is nothing
    // to connect that to the name.
    void AddName(string name)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);

        if (name.Length > 31)
        {
            throw InvalidName(name, $"is {name.Length.ToString(CultureInfo.InvariantCulture)} characters long. Excel allows 31.");
        }

        if (name.AsSpan().ContainsAny(refusedInNames))
        {
            throw InvalidName(name, "contains one of : \\ / ? * [ ], which Excel does not allow.");
        }

        if (name[0] == '\'' ||
            name[^1] == '\'')
        {
            throw InvalidName(name, "starts or ends with an apostrophe, which Excel does not allow.");
        }

        if (!XmlChars.IsValid(name))
        {
            throw InvalidName(name, "contains a character that XML does not allow.");
        }

        // Excel compares linguistically, so it also calls some pairs the same that this does not, such
        // as ß and ss. No comparison here agrees with it: the invariant culture catches a few of those,
        // and refuses m² beside m2, which Excel takes.
        if (!names.Add(name))
        {
            throw InvalidName(name, "is already in use. Excel ignores case when it compares them.");
        }
    }

    static ArgumentException InvalidName(string name, string problem) =>
        new($"The worksheet name '{name}' {problem}", nameof(name));

    void ThrowIfFinished()
    {
        if (finished)
        {
            throw new InvalidOperationException("Workbook has already been finalized. No more worksheets can be added.");
        }
    }
}
