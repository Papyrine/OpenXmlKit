namespace OpenXmlKit.Streaming;

/// <summary>
/// Writes an OPC package in forward-only mode to any writable stream,
/// including non-seekable streams. Produces valid .docx/.xlsx/.pptx files
/// without requiring a temporary <see cref="MemoryStream"/>.
/// </summary>
public sealed class OpenXmlPackageWriter :
    IAsyncDisposable,
    IDisposable
{
    /// <summary>
    /// Default size of the internal write buffer placed between <see cref="ZipArchive"/>
    /// and the caller-supplied target stream. Matches <see cref="Stream.CopyTo(Stream)"/>'s
    /// default copy-buffer size.
    /// </summary>
    public const int DefaultBufferSize = 81920;

    // UTF-8 without a byte-order mark, matching the Open XML SDK's own DOM save
    // (OpenXmlPartRootElement.Save), because some consumers cannot handle the BOM.
    internal static XmlWriterSettings XmlSettings = new()
    {
        CloseOutput = false,
        Encoding = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false),
    };

    BufferedWriteStream output;
    ZipArchive archive;
    CompressionLevel compressionLevel;
    List<(Uri PartUri, string ContentType)> contentTypes = [];
    RelationshipList relationships = new();
    HashSet<string> writtenParts = new(StringComparer.OrdinalIgnoreCase);
    OpenXmlPartEntry? currentEntry;
    bool finished;

    /// <summary>
    /// Creates a writer targeting the given stream. The stream need not be seekable.
    /// </summary>
    /// <param name="stream">Target stream (write-only is sufficient).</param>
    /// <param name="leaveOpen">Whether to leave the stream open after disposal.</param>
    /// <param name="bufferSize">
    /// Size of the internal write buffer placed between <see cref="ZipArchive"/> and
    /// the target stream. Defaults to <see cref="DefaultBufferSize"/> (80 KB). Pass
    /// <c>0</c> to disable buffering and write directly to the target stream. The
    /// asynchronous methods then still send what they wrote in one write.
    /// Larger buffers reduce the number of writes that reach the target, which
    /// matters most for remote sinks like SQL BLOB streams or cloud upload streams.
    /// </param>
    /// <param name="compressionLevel">
    /// Deflate compression level applied to every ZIP entry (parts, <c>.rels</c> and
    /// <c>[Content_Types].xml</c>). Defaults to <see cref="CompressionLevel.Optimal"/>.
    /// <see cref="CompressionLevel.Fastest"/> trades a larger package for less CPU,
    /// which can be worthwhile for large spreadsheets written to a fast sink.
    /// </param>
    public OpenXmlPackageWriter(Stream stream, bool leaveOpen = false, int bufferSize = DefaultBufferSize, CompressionLevel compressionLevel = CompressionLevel.Optimal)
    {
        this.compressionLevel = compressionLevel;

        output = new(stream, bufferSize, leaveOpen);
        archive = new(output, ZipArchiveMode.Create, leaveOpen: true);
    }

    /// <summary>
    /// Whether a part or the target has failed, so that there is no package to complete.
    /// </summary>
    internal bool HasFailed => output.HasFailed;

    /// <summary>
    /// Adds a package-level relationship (written to _rels/.rels on finalization).
    /// </summary>
    /// <returns>
    /// The relationship id: <paramref name="id"/> when one is given, and otherwise the next
    /// <c>rId{n}</c> not in use.
    /// </returns>
    /// <exception cref="ArgumentException">The package already has a relationship with this id.</exception>
    public string AddRelationship(Uri partUri, string relationshipType, string? id = null)
    {
        ThrowIfFinished();

        return relationships.Add(partUri, relationshipType, TargetMode.Internal, id);
    }

    /// <summary>
    /// Creates a new part entry in the package and returns a context object
    /// for writing content and part-level relationships.
    /// Only one part may be open at a time. The previous part is
    /// automatically closed when a new part is created or when the writer is disposed.
    /// </summary>
    public OpenXmlPartEntry CreatePart(Uri partUri, string contentType)
    {
        ThrowIfFinished();

        currentEntry?.Dispose();

        var entryPath = partUri.OriginalString.TrimStart('/');

        if (!writtenParts.Add(entryPath))
        {
            throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "A part with URI '{0}' has already been written.", partUri));
        }

        contentTypes.Add((partUri, contentType));

        var zipEntry = archive.CreateEntry(entryPath, compressionLevel);
        var stream = zipEntry.Open();

        currentEntry = new(archive, partUri, stream, compressionLevel);
        return currentEntry;
    }

    /// <summary>
    /// Creates a new part, writes the given element tree as its content,
    /// and closes the part in one call.
    /// </summary>
    public void WritePart(Uri partUri, string contentType, OpenXmlElement rootElement, IEnumerable<PartRelationship>? relationships = null) =>
        WriteXmlPart(partUri, contentType, rootElement.WriteTo, relationships);

    internal void WriteXmlPart(Uri partUri, string contentType, Action<XmlWriter> write, IEnumerable<PartRelationship>? relationships = null)
    {
        using var entry = CreatePart(partUri, contentType);

        try
        {
            WriteContent(entry, write, relationships);
            entry.Dispose();
        }
        catch
        {
            output.HasFailed = true;
            throw;
        }
    }

    static void WriteContent(OpenXmlPartEntry entry, Action<XmlWriter> write, IEnumerable<PartRelationship>? relationships)
    {
        if (relationships is not null)
        {
            foreach (var relationship in relationships)
            {
                entry.AddRelationship(relationship.TargetUri, relationship.RelationshipType, relationship.TargetMode, relationship.Id);
            }
        }

        using var xmlWriter = XmlWriter.Create(entry.Stream, XmlSettings);

        write(xmlWriter);
    }

    /// <summary>
    /// Creates a new part, writes the given element tree as its content and closes it, without
    /// writing to the target synchronously. Use it for a target that allows no synchronous writes,
    /// such as an ASP.NET Core response body.
    /// </summary>
    /// <remarks>
    /// Serializing the elements is synchronous. The compressed bytes are kept until that is done,
    /// and then sent. To keep less than a whole part, write it with <see cref="CreatePart"/> and
    /// call <see cref="FlushAsync"/> as it goes.
    /// </remarks>
    public Task WritePartAsync(Uri partUri, string contentType, OpenXmlElement rootElement, IEnumerable<PartRelationship>? relationships = null, Cancel cancel = default) =>
        WriteAsync(() => WritePart(partUri, contentType, rootElement, relationships), cancel);

    /// <summary>
    /// Runs <paramref name="write"/> with what it writes held back, and then sends that asynchronously.
    /// </summary>
    internal async Task<T> WriteAsync<T>(Func<T> write, Cancel cancel)
    {
        cancel.ThrowIfCancellationRequested();

        T result;
        output.Hold = true;
        try
        {
            result = write();
        }
        finally
        {
            output.Hold = false;
        }

        await output.PushAsync(cancel);
        return result;
    }

    /// <inheritdoc cref="WriteAsync{T}"/>
    internal Task WriteAsync(Action write, Cancel cancel) =>
        WriteAsync(
            () =>
            {
                write();
                return true;
            },
            cancel);

    /// <summary>
    /// Writes a part whose children are written as they arrive, sending what has built up as it goes,
    /// so neither the children nor the compressed part have to be in memory at once.
    /// </summary>
    internal async Task WriteXmlPartAsync(
        Uri partUri,
        string contentType,
        Action<XmlWriter> start,
        IAsyncEnumerable<OpenXmlElement> children,
        Action<XmlWriter> end,
        Cancel cancel)
    {
        // Held throughout, since closing the part before it also writes.
        output.Hold = true;
        try
        {
            using var entry = CreatePart(partUri, contentType);

            try
            {
                using (var xmlWriter = XmlWriter.Create(entry.Stream, XmlSettings))
                {
                    start(xmlWriter);

                    await foreach (var child in children.WithCancellation(cancel))
                    {
                        child.WriteTo(xmlWriter);

                        if (output.IsFull)
                        {
                            await output.PushAsync(cancel);
                        }
                    }

                    end(xmlWriter);
                }

                entry.Dispose();
            }
            catch
            {
                output.HasFailed = true;
                throw;
            }
        }
        finally
        {
            output.Hold = false;
        }

        await output.PushAsync(cancel);
    }

    /// <summary>
    /// Writes _rels/.rels and [Content_Types].xml into the ZIP. Called by
    /// <see cref="Dispose"/> and <see cref="DisposeAsync"/>; does not itself
    /// write the ZIP central directory (the archive must be disposed for that).
    /// </summary>
    internal void Finish()
    {
        if (finished)
        {
            return;
        }

        finished = true;

        currentEntry?.Dispose();
        currentEntry = null;

        WritePackageRelationships();
        WriteContentTypes();
    }

    /// <summary>
    /// Disposes the writer, finalizing the package if not already done. After a part or the
    /// target has failed there is no package to finalize, so nothing more is written.
    /// </summary>
    public void Dispose()
    {
        try
        {
            if (!HasFailed)
            {
                Finish();
                archive.Dispose();
            }
        }
        catch
        {
            output.HasFailed = true;
            throw;
        }
        finally
        {
            output.Dispose();
        }
    }

    /// <summary>
    /// Asynchronously disposes the writer, finalizing the package if not already done.
    /// What is still to be written, including the ZIP central directory, goes to the target
    /// stream via <see cref="Stream.WriteAsync(ReadOnlyMemory{byte}, CancellationToken)"/>,
    /// so the calling thread is not blocked on network I/O.
    /// After a part or the target has failed there is no package to finalize, so nothing
    /// more is written.
    /// </summary>
    public async ValueTask DisposeAsync()
    {
        try
        {
            if (!HasFailed)
            {
                // What finishing writes would otherwise reach the target synchronously if it
                // happened to fill the buffer.
                output.Hold = true;
                Finish();
                await archive.DisposeAsync();
            }
        }
        catch
        {
            output.HasFailed = true;
            throw;
        }
        finally
        {
            await output.DisposeAsync();
        }
    }

    /// <summary>
    /// Asynchronously flushes any bytes currently sitting in the internal write
    /// buffer to the target stream via
    /// <see cref="Stream.WriteAsync(ReadOnlyMemory{byte}, CancellationToken)"/>.
    /// Useful to push accumulated bytes to a remote sink between parts, or between the
    /// elements of a part from <see cref="CreatePart"/>. A no-op when the writer is
    /// unbuffered (<c>bufferSize: 0</c>) or the buffer is empty.
    /// </summary>
    /// <remarks>
    /// Bytes that fill the buffer between calls are still written synchronously. On a target
    /// that allows no synchronous writes, use <see cref="WritePartAsync"/>, or call this often
    /// enough that less than a buffer of compressed bytes builds up in between.
    /// </remarks>
    public Task FlushAsync(Cancel cancel = default) =>
        output.FlushAsync(cancel);

    void WritePackageRelationships()
    {
        if (relationships.Items.Count == 0)
        {
            return;
        }

        var entry = archive.CreateEntry("_rels/.rels", compressionLevel);
        using var stream = entry.Open();
        WriteRelationshipsXml(stream, relationships.Items);
    }

    internal static void WriteRelationshipsXml(Stream stream, List<PartRelationship> relationships)
    {
        using var writer = XmlWriter.Create(stream, XmlSettings);

        writer.WriteStartDocument();
        writer.WriteStartElement("Relationships", "http://schemas.openxmlformats.org/package/2006/relationships");

        foreach (var relationship in relationships)
        {
            writer.WriteStartElement("Relationship");
            writer.WriteAttributeString("Id", relationship.Id);
            writer.WriteAttributeString("Type", relationship.RelationshipType);
            writer.WriteAttributeString("Target", relationship.TargetUri.OriginalString);

            if (relationship.TargetMode == TargetMode.External)
            {
                writer.WriteAttributeString("TargetMode", "External");
            }

            writer.WriteEndElement();
        }

        writer.WriteEndElement();
    }

    void WriteContentTypes()
    {
        var entry = archive.CreateEntry("[Content_Types].xml", compressionLevel);
        using var stream = entry.Open();
        using var writer = XmlWriter.Create(stream, XmlSettings);

        writer.WriteStartDocument();
        writer.WriteStartElement("Types", "http://schemas.openxmlformats.org/package/2006/content-types");

        writer.WriteStartElement("Default");
        writer.WriteAttributeString("Extension", "rels");
        writer.WriteAttributeString("ContentType", "application/vnd.openxmlformats-package.relationships+xml");
        writer.WriteEndElement();

        writer.WriteStartElement("Default");
        writer.WriteAttributeString("Extension", "xml");
        writer.WriteAttributeString("ContentType", "application/xml");
        writer.WriteEndElement();

        foreach (var (partUri, contentType) in contentTypes)
        {
            writer.WriteStartElement("Override");
            var partName = GetPartName(partUri);
            writer.WriteAttributeString("PartName", partName);
            writer.WriteAttributeString("ContentType", contentType);
            writer.WriteEndElement();
        }

        writer.WriteEndElement();
    }

    static string GetPartName(Uri partUri)
    {
        var originalString = partUri.OriginalString;
        if (originalString.Length > 0 &&
            originalString[0] == '/')
        {
            return originalString;
        }

        return "/" + originalString;
    }

    void ThrowIfFinished()
    {
        if (finished)
        {
            throw new InvalidOperationException("The package writer has already been finalized. No more parts can be added.");
        }

        if (HasFailed)
        {
            throw new InvalidOperationException("A part or the target stream has failed, so the package cannot be completed.");
        }
    }
}
