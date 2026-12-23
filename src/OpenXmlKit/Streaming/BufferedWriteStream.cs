using System.Buffers;

/// <summary>
/// Write-only, forward-only buffer between a sync writer (e.g. <see cref="ZipArchive"/>
/// in Create mode) and a target stream that benefits from larger/async writes
/// (e.g. a SQL BLOB stream or HTTP response body).
///
/// Sync <see cref="Write(byte[], int, int)"/> calls accumulate in a managed
/// buffer; the buffer is pushed to the target via sync <c>Write</c> when it
/// fills. While <see cref="Hold"/> is on it grows instead, so that nothing is
/// written synchronously, and <see cref="PushAsync"/> sends what has built up.
///
/// A buffer size of 0 passes everything straight on, unless it is held.
///
/// The buffer comes from the shared pool. For a small document it is most of what writing one
/// allocates.
/// </summary>
sealed class BufferedWriteStream(Stream target, int bufferSize, bool leaveOpen) :
    Stream
{
    // What the buffer is emptied at. The array itself can be longer: the pool rounds up, and holding
    // grows it.
    readonly int limit = Math.Max(bufferSize, 0);
    byte[] buffer = bufferSize > 0 ? ArrayPool<byte>.Shared.Rent(bufferSize) : [];
    int count;
    bool disposed;
    bool hasWritten;

    /// <summary>
    /// Set once what has been written cannot become a package: the target refused some of it, or a
    /// part could not be written. From then on everything is dropped, so that disposing of whatever
    /// is still open neither adds to the target nor throws over the exception already on its way.
    /// </summary>
    public bool HasFailed { get; set; }

    /// <summary>
    /// Keeps synchronous writes, however many, rather than passing them on. For a target such as an
    /// ASP.NET Core response, which refuses them.
    /// </summary>
    public bool Hold { get; set; }

    /// <summary>
    /// Empties the target before the first write to it, which has to be one that can seek. Until then it
    /// is left as it was.
    /// </summary>
    public bool ReplaceContent { get; init; }

    /// <summary>
    /// Whether there is a whole buffer for <see cref="PushAsync"/> to send.
    /// </summary>
    public bool IsFull => count >= limit;

    public override bool CanRead => false;
    public override bool CanSeek => false;
    public override bool CanWrite => true;

    public override long Length => throw new NotSupportedException();

    public override long Position
    {
        get => throw new NotSupportedException();
        set => throw new NotSupportedException();
    }

    public override int Read(byte[] buffer, int offset, int count) =>
        throw new NotSupportedException();

    public override long Seek(long offset, SeekOrigin origin) =>
        throw new NotSupportedException();

    public override void SetLength(long value) =>
        throw new NotSupportedException();

    public override void Write(byte[] buffer, int offset, int count) =>
        Write(buffer.AsSpan(offset, count));

    // Overridden because ZipArchive calls it, and the base implementation copies into another
    // array first.
    public override void Write(ReadOnlySpan<byte> source)
    {
        if (HasFailed)
        {
            return;
        }

        ObjectDisposedException.ThrowIf(disposed, this);

        if (Hold)
        {
            EnsureCapacity(count + source.Length);
            source.CopyTo(buffer.AsSpan(count));
            count += source.Length;
            return;
        }

        if (limit == 0)
        {
            FlushBufferSync();
            WriteToTarget(source);
            return;
        }

        while (source.Length > 0)
        {
            if (count >= limit)
            {
                FlushBufferSync();
            }

            var toCopy = Math.Min(source.Length, limit - count);
            source[..toCopy].CopyTo(buffer.AsSpan(count));
            count += toCopy;
            source = source[toCopy..];
        }
    }

    public override Task WriteAsync(byte[] buffer, int offset, int count, Cancel cancel) =>
        WriteAsync(buffer.AsMemory(offset, count), cancel).AsTask();

    public override async ValueTask WriteAsync(ReadOnlyMemory<byte> source, Cancel cancel = default)
    {
        if (HasFailed)
        {
            return;
        }

        ObjectDisposedException.ThrowIf(disposed, this);

        if (limit == 0)
        {
            await FlushAsync(cancel);
            await WriteToTargetAsync(source, cancel);
            return;
        }

        while (source.Length > 0)
        {
            if (count >= limit)
            {
                await PushAsync(cancel);
            }

            var toCopy = Math.Min(source.Length, limit - count);
            source.Span[..toCopy].CopyTo(buffer.AsSpan(count));
            count += toCopy;
            source = source[toCopy..];
        }
    }

    /// <summary>
    /// Does nothing. It is not the caller asking for the bytes to be sent, which is
    /// <see cref="FlushAsync"/>, but <see cref="XmlWriter"/> and <see cref="ZipArchive"/> doing it at
    /// the end of every part. Passing that on would write to the target synchronously each time,
    /// however little had built up.
    /// </summary>
    public override void Flush()
    {
    }

    public override async Task FlushAsync(Cancel cancel)
    {
        await PushAsync(cancel);

        if (count > 0 &&
            !HasFailed)
        {
            var toWrite = count;
            count = 0;
            await WriteToTargetAsync(buffer.AsMemory(0, toWrite), cancel);
        }
    }

    /// <summary>
    /// Sends as many whole buffers as have built up, and keeps the rest. So what was held reaches
    /// the target in writes of the same size as anything else.
    /// </summary>
    public async Task PushAsync(Cancel cancel)
    {
        if (HasFailed)
        {
            return;
        }

        var size = limit == 0 ? count : limit;
        var sent = 0;
        while (count > sent &&
               count - sent >= size)
        {
            await WriteToTargetAsync(buffer.AsMemory(sent, size), cancel);
            sent += size;
        }

        if (sent > 0)
        {
            count -= sent;
            buffer.AsSpan(sent, count).CopyTo(buffer);
        }
    }

    void EnsureCapacity(int required)
    {
        if (required > buffer.Length)
        {
            var larger = ArrayPool<byte>.Shared.Rent(Math.Max(required, buffer.Length * 2));
            buffer.AsSpan(0, count).CopyTo(larger);
            ReturnBuffer();
            buffer = larger;
        }
    }

    // After a failure the target may still hold the buffer. A cancelled write in particular can be
    // running when its exception gets here, and would then send whatever the next user of the array
    // puts in it. So it is left to the garbage collector.
    void ReturnBuffer()
    {
        if (buffer.Length > 0 &&
            !HasFailed)
        {
            ArrayPool<byte>.Shared.Return(buffer);
        }

        buffer = [];
    }

    void FlushBufferSync()
    {
        if (count == 0 ||
            HasFailed)
        {
            return;
        }

        var toWrite = count;
        count = 0;

        // The array overload, since a target that overrides only that one copies a span first.
        try
        {
            Starting();
            target.Write(buffer, 0, toWrite);
        }
        catch
        {
            HasFailed = true;
            throw;
        }
    }

    void Starting()
    {
        if (ReplaceContent &&
            !hasWritten)
        {
            target.SetLength(0);
        }

        hasWritten = true;
    }

    void WriteToTarget(ReadOnlySpan<byte> bytes)
    {
        try
        {
            Starting();
            target.Write(bytes);
        }
        catch
        {
            HasFailed = true;
            throw;
        }
    }

    async ValueTask WriteToTargetAsync(ReadOnlyMemory<byte> bytes, Cancel cancel)
    {
        try
        {
            Starting();
            await target.WriteAsync(bytes, cancel);
        }
        catch
        {
            HasFailed = true;
            throw;
        }
    }

    protected override void Dispose(bool disposing)
    {
        if (disposed)
        {
            return;
        }

        disposed = true;

        if (disposing)
        {
            try
            {
                FlushBufferSync();
            }
            finally
            {
                ReturnBuffer();

                if (!leaveOpen)
                {
                    target.Dispose();
                }
            }
        }

        base.Dispose(disposing);
    }

    public override async ValueTask DisposeAsync()
    {
        if (disposed)
        {
            return;
        }

        disposed = true;

        try
        {
            await FlushAsync(Cancel.None);
        }
        finally
        {
            ReturnBuffer();

            if (!leaveOpen)
            {
                await target.DisposeAsync();
            }
        }
    }
}
