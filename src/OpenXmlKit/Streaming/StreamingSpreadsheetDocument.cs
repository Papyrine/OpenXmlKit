using System.Buffers;

namespace OpenXmlKit.Streaming;

/// <summary>
/// Writes a workbook that is an ordinary <see cref="SpreadsheetDocument"/> except for the rows of its
/// worksheets, which are written to the target one at a time.
/// </summary>
/// <remarks>
/// Build everything else in <see cref="Document"/> with the Open XML SDK: the workbook, styles, defined
/// names, comments, tables, custom xml. Any part the SDK can make can be in it. It is held in memory
/// until <see cref="CompleteAsync"/>, which is small for most workbooks, since it is the rows that are
/// large.
/// <para>
/// Use <see cref="StreamingWorkbookBuilder"/> for a workbook that is only worksheets.
/// </para>
/// <para>
/// <see cref="CompleteAsync"/> is what finishes the file. Disposing without it, as an exception on the
/// way there does, writes nothing more, so what has been written cannot be taken for a whole workbook.
/// </para>
/// <para>
/// Nothing is written to the target synchronously, so it can be one that does not allow that, such as
/// an ASP.NET Core response body.
/// </para>
/// </remarks>
public sealed class StreamingSpreadsheetDocument : IAsyncDisposable
{
    const int copySize = 16384;

    BufferedWriteStream output;
    ZipArchive archive;
    CompressionLevel compressionLevel;
    MemoryStream package = new();
    Dictionary<WorksheetPart, StreamingWorksheet> worksheets = [];
    HashSet<string> written = new(StringComparer.OrdinalIgnoreCase);

    // The worksheet that is part way through being written. A zip takes one entry at a time.
    StreamingWorksheet? current;
    bool completed;
    bool disposed;

    /// <summary>
    /// Creates a workbook that is written to <paramref name="stream"/>, which need not be seekable.
    /// </summary>
    /// <param name="stream">
    /// Where to write. As with <see cref="SpreadsheetDocument.Create(Stream, SpreadsheetDocumentType)"/>,
    /// the content of a stream that can be read and sought is replaced. That is not done until there is
    /// something to write, so a failure before then leaves it as it was.
    /// </param>
    /// <param name="leaveOpen">Whether to leave the stream open after disposal.</param>
    /// <param name="bufferSize">
    /// How much is written to <paramref name="stream"/> at a time. Defaults to
    /// <see cref="OpenXmlPackageWriter.DefaultBufferSize"/> (80 KB).
    /// </param>
    /// <param name="compressionLevel">Deflate compression level applied to every part.</param>
    public StreamingSpreadsheetDocument(
        Stream stream,
        bool leaveOpen = false,
        int bufferSize = OpenXmlPackageWriter.DefaultBufferSize,
        CompressionLevel compressionLevel = CompressionLevel.Optimal)
    {
        this.compressionLevel = compressionLevel;
        output = new(stream, bufferSize, leaveOpen)
        {
            Hold = true,
            ReplaceContent = stream is { CanRead: true, CanSeek: true }
        };
        archive = new(output, ZipArchiveMode.Create, leaveOpen: true);

        // Saved by CompleteAsync, and only by that. Saving on dispose would do it after a failure as
        // well, where it could throw over the exception already on its way.
        Document = SpreadsheetDocument.Create(package, SpreadsheetDocumentType.Workbook, autoSave: false);
        // Only read back, by CompleteAsync, which compresses what it copies.
        Document.CompressionOption = CompressionOption.NotCompressed;
    }

    /// <summary>
    /// The workbook, which starts out empty. Add to it as to any other, and pass the worksheets with
    /// rows to stream to <see cref="StartWorksheet"/>. A worksheet that is not passed to it is written
    /// with the rest of the workbook.
    /// </summary>
    /// <remarks>
    /// Do not save or dispose it. <see cref="CompleteAsync"/> does both.
    /// </remarks>
    public SpreadsheetDocument Document { get; }

    /// <summary>
    /// Starts writing the rows of a worksheet. If <paramref name="part"/> has no
    /// <see cref="WorksheetPart.Worksheet"/> it is given an empty one.
    /// </summary>
    /// <param name="part">A worksheet part of <see cref="Document"/>.</param>
    /// <param name="holdRows">
    /// Whether to keep the rows until the worksheet is completed, as compressed xml. That lets what
    /// comes before them in the file be worked out from them, column widths above all. When this is
    /// <c>false</c> the rows go to the target as they are written, and only one worksheet at a time can
    /// be written.
    /// </param>
    /// <exception cref="ArgumentException"><paramref name="part"/> is not in <see cref="Document"/>.</exception>
    /// <exception cref="InvalidOperationException">
    /// The worksheet has already been started, another is part way through being written, or part of the
    /// document has failed.
    /// </exception>
    public StreamingWorksheet StartWorksheet(WorksheetPart part, bool holdRows = false)
    {
        ThrowIfFinished();

        if (!ReferenceEquals(part.OpenXmlPackage, Document))
        {
            throw new ArgumentException("The worksheet part belongs to another document.", nameof(part));
        }

        if (worksheets.ContainsKey(part))
        {
            throw new InvalidOperationException($"The worksheet of {part.Uri} has already been started.");
        }

        var worksheet = new StreamingWorksheet(this, part, holdRows);
        if (!holdRows)
        {
            Claim(worksheet);
        }

        worksheets.Add(part, worksheet);
        return worksheet;
    }

    /// <summary>
    /// Writes the rest of the workbook, which finishes the file.
    /// </summary>
    /// <exception cref="InvalidOperationException">
    /// A worksheet that was started has not been completed, one was changed after it was completed, or
    /// part of the document has failed.
    /// </exception>
    public async Task CompleteAsync(Cancel cancel = default)
    {
        ThrowIfFinished();
        cancel.ThrowIfCancellationRequested();

        foreach (var worksheet in worksheets.Values)
        {
            worksheet.ThrowIfNotWritten();
        }

        try
        {
            // Closes the package as well, without which it is not whole.
            Document.Save();
            Document.Dispose();
            await CopyPackage(cancel);
            // Writes the central directory.
            archive.Dispose();
            await output.FlushAsync(cancel);
            completed = true;
        }
        catch
        {
            Fail();
            throw;
        }
    }

    // Everything but the worksheets that have been written. Theirs here have no rows.
    async Task CopyPackage(Cancel cancel)
    {
        package.Position = 0;
        using var source = new ZipArchive(package, ZipArchiveMode.Read, leaveOpen: true);
        foreach (var from in source.Entries)
        {
            if (written.Contains(from.FullName))
            {
                continue;
            }

            using var fromStream = from.Open();
            using var toStream = archive.CreateEntry(from.FullName, compressionLevel).Open();
            await Copy(fromStream, toStream, cancel);
        }
    }

    internal async Task Copy(Stream from, Stream to, Cancel cancel)
    {
        var buffer = ArrayPool<byte>.Shared.Rent(copySize);
        try
        {
            while (true)
            {
                // From memory, so there is nothing to wait for.
                var read = from.Read(buffer);
                if (read == 0)
                {
                    return;
                }

                to.Write(buffer.AsSpan(0, read));
                await Push(cancel);
            }
        }
        finally
        {
            ArrayPool<byte>.Shared.Return(buffer);
        }
    }

    /// <summary>
    /// Sends what has built up, once there is enough of it to be worth a write.
    /// </summary>
    internal ValueTask Push(Cancel cancel)
    {
        if (output.IsFull)
        {
            return new(output.PushAsync(cancel));
        }

        return ValueTask.CompletedTask;
    }

    /// <summary>
    /// Makes <paramref name="worksheet"/> the one being written.
    /// </summary>
    internal void Claim(StreamingWorksheet worksheet)
    {
        if (current != null)
        {
            throw new InvalidOperationException($"The worksheet of {current.Uri} is part way through being written. Complete it first, or hold the rows of the others.");
        }

        current = worksheet;
    }

    internal Stream OpenEntry(Uri partUri)
    {
        var name = partUri.OriginalString.TrimStart('/');
        written.Add(name);
        return archive.CreateEntry(name, compressionLevel).Open();
    }

    internal void Release() =>
        current = null;

    /// <summary>
    /// Stops anything more from being written, since it cannot become a workbook any more.
    /// </summary>
    internal void Fail() =>
        output.HasFailed = true;

    internal void ThrowIfFinished()
    {
        ObjectDisposedException.ThrowIf(disposed, this);

        if (completed)
        {
            throw new InvalidOperationException("The workbook has already been completed.");
        }

        if (output.HasFailed)
        {
            throw new InvalidOperationException("A worksheet or the target stream has failed, so the workbook cannot be completed.");
        }
    }

    /// <summary>
    /// Closes the target, unless it is to be left open. Without <see cref="CompleteAsync"/> having been
    /// called, nothing more is written to it, and what has been written is not a whole workbook.
    /// </summary>
    public async ValueTask DisposeAsync()
    {
        if (disposed)
        {
            return;
        }

        disposed = true;

        if (!completed)
        {
            Fail();
        }

        try
        {
            foreach (var worksheet in worksheets.Values)
            {
                worksheet.Abandon();
            }

            Document.Dispose();
        }
        finally
        {
            await output.DisposeAsync();
        }
    }
}
