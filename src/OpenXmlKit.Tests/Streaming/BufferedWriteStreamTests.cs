using System.Buffers;

public class BufferedWriteStreamTests
{
    [Test]
    public async Task WriteAsync_SpillsViaTargetWriteAsync_NotSyncWrite()
    {
        using var stream = new MemoryStream();
        var tracker = new SyncAsyncTrackingStream(stream);

        // 16-byte buffer with a 48-byte async write forces 3 spills during WriteAsync.
        // Every spill must go through target.WriteAsync — that's what distinguishes
        // the override from the base-Stream sync fallback.
        await using var buffered = new BufferedWriteStream(tracker, bufferSize: 16, leaveOpen: true);

        await buffered.WriteAsync(new byte[48]);

        using (Assert.Multiple())
        {
            await Assert.That(tracker.AsyncWriteCalls).IsGreaterThanOrEqualTo(2).Because("Spills inside WriteAsync should use target.WriteAsync, not sync Write");
            await Assert.That(tracker.SyncWriteCalls).IsZero().Because("WriteAsync must not fall back to target.Write");
        }
    }

    [Test]
    public async Task WriteAsync_AccumulatesUntilDisposeAsync_WhenFitsInBuffer()
    {
        using var stream = new MemoryStream();
        var tracker = new SyncAsyncTrackingStream(stream);

        await using (var buffered = new BufferedWriteStream(tracker, bufferSize: 1024, leaveOpen: true))
        {
            await buffered.WriteAsync(new byte[100]);
            await Assert.That(tracker.TotalBytesWritten).IsZero().Because("Small async writes that fit should accumulate, not reach the target");
        }

        await Assert.That(tracker.TotalBytesWritten).IsEqualTo(100).Because("DisposeAsync should flush the accumulated bytes");
        await Assert.That(tracker.AsyncWriteCalls).IsGreaterThanOrEqualTo(1);
    }

    [Test]
    public async Task Write_SyncSpillsViaTargetWrite()
    {
        using var stream = new MemoryStream();
        var tracker = new SyncAsyncTrackingStream(stream);

        using var buffered = new BufferedWriteStream(tracker, bufferSize: 16, leaveOpen: true);
        buffered.Write(new byte[48], 0, 48);
        buffered.Flush();

        using (Assert.Multiple())
        {
            await Assert.That(tracker.SyncWriteCalls).IsGreaterThan(0).Because("Sync Write should spill via target.Write");
            await Assert.That(tracker.AsyncWriteCalls).IsZero();
        }
    }

    [Test]
    public async Task Dispose_LeaveOpen_DoesNotDisposeTarget()
    {
        using var stream = new MemoryStream();
        var tracker = new SyncAsyncTrackingStream(stream);

        using (var buffered = new BufferedWriteStream(tracker, bufferSize: 16, leaveOpen: true))
        {
            buffered.Write([1, 2, 3], 0, 3);
        }

        await Assert.That(() => stream.WriteByte(0)).ThrowsNothing();
    }

    [Test]
    public async Task DisposeAsync_LeaveOpen_DoesNotDisposeTarget()
    {
        using var stream = new MemoryStream();
        var tracker = new SyncAsyncTrackingStream(stream);

        await using (var buffered = new BufferedWriteStream(tracker, bufferSize: 16, leaveOpen: true))
        {
            await buffered.WriteAsync(new byte[] { 1, 2, 3 });
        }

        await Assert.That(() => stream.WriteByte(0)).ThrowsNothing();
    }

    [Test]
    public async Task Write_ASpanLargerThanTheBuffer()
    {
        using var stream = new MemoryStream();
        var tracker = new SyncAsyncTrackingStream(stream);
        var bytes = Enumerable.Range(0, 100).Select(_ => (byte) _).ToArray();

        await using (var buffered = new BufferedWriteStream(tracker, bufferSize: 16, leaveOpen: true))
        {
            buffered.Write(bytes.AsSpan(0, 10));
            buffered.Write(bytes.AsSpan(10));
        }

        await Assert.That(stream.ToArray()).IsEquivalentTo(bytes, CollectionOrdering.Matching);
        // The array from the pool is longer than this. The writes are still the size asked for.
        await Assert.That(tracker.SyncWriteCalls).IsEqualTo(6);
    }

    // The array has gone back to the pool by then, so writing to it would be writing to whatever
    // has rented it since.
    [Test]
    public async Task Write_AfterDispose()
    {
        var buffered = new BufferedWriteStream(new MemoryStream(), bufferSize: 16, leaveOpen: false);
        buffered.Dispose();

        Assert.ThrowsExactly<ObjectDisposedException>(() => buffered.Write([1], 0, 1));
        await Assert.ThrowsExactlyAsync<ObjectDisposedException>(async () => await buffered.WriteAsync(new byte[] { 1 }));
    }

    // A cancelled write can still be running, and it would send what the next user of the array
    // puts in it.
    [Test]
    public async Task CancelledWrite_KeepsItsBuffer()
    {
        var target = new UnfinishedWriteStream();
        var buffered = new BufferedWriteStream(target, bufferSize: 1024, leaveOpen: true);
        buffered.Write(Enumerable.Repeat((byte) 1, 1000).ToArray(), 0, 1000);

        await Assert.ThrowsAsync<OperationCanceledException>(() => buffered.FlushAsync(new(canceled: true)));
        buffered.Dispose();

        await Assert.That(OverwritesWhatThePoolHandsOut(target.Pending)).IsFalse();
    }

    // Not a test of the pool, but that what one writer returns is there for the next.
    [Test]
    public async Task SmallDocument_DoesNotAllocateABuffer()
    {
        // The pool can be trimmed at any time, so the best of a few.
        var allocated = Enumerable.Range(0, 10).Min(_ => WriteSmallDocument());

        await Assert.That(allocated).IsLessThan(OpenXmlPackageWriter.DefaultBufferSize);
    }

    static long WriteSmallDocument()
    {
        var before = GC.GetAllocatedBytesForCurrentThread();
        using (var word = new StreamingWordDocumentBuilder(Stream.Null))
        {
            word.WriteDocument(new(new W.Body(new W.Paragraph(new W.Run(new W.Text("Small"))))));
        }

        return GC.GetAllocatedBytesForCurrentThread() - before;
    }

    static bool OverwritesWhatThePoolHandsOut(ReadOnlyMemory<byte> memory)
    {
        var before = memory.ToArray();
        var rented = Enumerable.Range(0, 100)
            .Select(_ => ArrayPool<byte>.Shared.Rent(1024))
            .ToList();
        foreach (var array in rented)
        {
            array.AsSpan().Fill(2);
        }

        var changed = !memory.Span.SequenceEqual(before);
        foreach (var array in rented)
        {
            ArrayPool<byte>.Shared.Return(array);
        }

        return changed;
    }

    /// <summary>
    /// Reports a write as cancelled while it still has the bytes to send.
    /// </summary>
    class UnfinishedWriteStream : MemoryStream
    {
        public ReadOnlyMemory<byte> Pending { get; private set; }

        public override ValueTask WriteAsync(ReadOnlyMemory<byte> buffer, Cancel cancel = default)
        {
            Pending = buffer;
            return ValueTask.FromCanceled(cancel);
        }
    }
}
