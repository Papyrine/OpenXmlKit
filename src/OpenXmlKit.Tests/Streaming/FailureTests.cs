using DocumentFormat.OpenXml.Spreadsheet;

/// <summary>
/// What is left behind when a package cannot be completed: the exception that caused it, a closed
/// target, and nothing written after the failure.
/// </summary>
public class FailureTests
{
    static Uri documentUri = new("/word/document.xml", UriKind.Relative);

    const string documentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";

    // The name goes into workbook.xml, which is written on dispose, so that is where it fails.
    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task MainPartThatCannotBeWritten(bool async)
    {
        var target = new FailingStream();

        await Assert.ThrowsExactlyAsync<ArgumentException>(() =>
            Use(
                new StreamingWorkbookBuilder(target),
                async,
                _ => _.AddWorksheet("bad\u0001name", new(new SheetData()))));

        await Assert.That(target.IsDisposed).IsTrue();
    }

    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task PartThatCannotBeWritten(bool async)
    {
        var target = new FailingStream();

        await Assert.ThrowsExactlyAsync<ArgumentException>(() =>
            Use(
                new StreamingWordDocumentBuilder(target),
                async,
                _ => _.WriteDocument(new(new W.Body(new W.Paragraph(new W.Run(new W.Text("bad\u0001"))))))));

        await Assert.That(target.IsDisposed).IsTrue();
    }

    // The target used to be written to again on dispose, and what that threw replaced the cause.
    [Test]
    [MatrixDataSource]
    public async Task TargetThatFails(
        [Matrix(false, true)] bool async,
        [Matrix(0, 1024)] int bufferSize)
    {
        var target = new FailingStream(failAfter: 5000);

        var exception = await Assert.ThrowsExactlyAsync<IOException>(() =>
            Use(
                new StreamingWordDocumentBuilder(target, bufferSize: bufferSize),
                async,
                _ => _.WriteDocument(LargeDocument())));

        using (Assert.Multiple())
        {
            await Assert.That(exception!.Message).IsEqualTo(FailingStream.Message);
            await Assert.That(target.IsDisposed).IsTrue();
            await Assert.That(target.WritesAfterFailure).IsZero();
        }
    }

    [Test]
    public async Task TargetThatFails_WritingThroughAPartEntry()
    {
        var target = new FailingStream(failAfter: 5000);

        await Assert.ThrowsExactlyAsync<IOException>(() =>
            Use(
                StreamingDocument.CreateWord(target, bufferSize: 1024),
                async: true,
                _ =>
                {
                    using var entry = _.CreatePart(documentUri, documentType);
                    entry.AddRelationship(new("styles.xml", UriKind.Relative), "type");
                    using var writer = OpenXmlWriter.Create(entry.Stream, new UTF8Encoding(false));
                    writer.WriteElement(LargeDocument());
                }));

        using (Assert.Multiple())
        {
            await Assert.That(target.IsDisposed).IsTrue();
            await Assert.That(target.WritesAfterFailure).IsZero();
        }
    }

    [Test]
    public async Task TargetThatFails_LeaveOpen()
    {
        var target = new FailingStream(failAfter: 5000);

        await Assert.ThrowsExactlyAsync<IOException>(() =>
            Use(
                new StreamingWordDocumentBuilder(target, leaveOpen: true, bufferSize: 1024),
                async: true,
                _ => _.WriteDocument(LargeDocument())));

        await Assert.That(target.IsDisposed).IsFalse();
    }

    [Test]
    public async Task CancelledFlush()
    {
        var target = new FailingStream();
        var writer = StreamingDocument.CreateWord(target);
        writer.CreatePart(documentUri, documentType)
            .Stream.Write(new byte[100]);

        await Assert.ThrowsAsync<OperationCanceledException>(() => writer.FlushAsync(new(canceled: true)));
        await writer.DisposeAsync();

        using (Assert.Multiple())
        {
            await Assert.That(target.IsDisposed).IsTrue();
            await Assert.That(target.WritesAfterFailure).IsZero();
        }
    }

    // A caller that carries on would otherwise be given a package with half a part in it.
    [Test]
    public async Task NothingCanBeAddedAfterAFailure()
    {
        using var stream = new MemoryStream();
        await using var writer = StreamingDocument.CreateWord(stream);

        Assert.ThrowsExactly<ArgumentException>(() =>
            writer.WritePart(documentUri, documentType, new W.Document(new W.Body(new W.Paragraph(new W.Run(new W.Text("\u0001")))))));

        Assert.ThrowsExactly<InvalidOperationException>(() =>
            writer.WritePart(new("/word/styles.xml", UriKind.Relative), "type", new W.Styles()));
        Assert.ThrowsExactly<InvalidOperationException>(() =>
            writer.AddRelationship(new("/word/styles.xml", UriKind.Relative), "type"));
    }

    // Asking for a part twice is refused before anything is written, so the package is still good.
    [Test]
    public async Task RefusedPart_DoesNotFailThePackage()
    {
        using var stream = new MemoryStream();
        await using (var writer = StreamingDocument.CreateWord(stream, leaveOpen: true))
        {
            writer.WritePart(documentUri, documentType, new W.Document(new W.Body(new W.Paragraph(new W.Run(new W.Text("Kept"))))));
            Assert.ThrowsExactly<InvalidOperationException>(() =>
                writer.WritePart(documentUri, documentType, new W.Document(new W.Body())));
        }

        stream.Position = 0;
        using var document = WordprocessingDocument.Open(stream, false);
        await Assert.That(document.MainDocumentPart!.Document!.InnerText).IsEqualTo("Kept");
    }

    static async Task Use<T>(T writer, bool async, Action<T> action)
        where T : IDisposable, IAsyncDisposable
    {
        if (async)
        {
            await using (writer)
            {
                action(writer);
            }
        }
        else
        {
            using (writer)
            {
                action(writer);
            }
        }
    }

    // Numbers that do not repeat, so that it is still large once compressed.
    static W.Document LargeDocument()
    {
        var random = new Random(1);
        return new(
            new W.Body(
                Enumerable.Range(0, 5000)
                    .Select(_ => new W.Paragraph(
                        new W.Run(
                            new W.Text(random.NextInt64().ToString(CultureInfo.InvariantCulture)))))));
    }

    /// <summary>
    /// A target that takes so many bytes and then refuses the rest.
    /// </summary>
    class FailingStream(long failAfter = long.MaxValue) : Stream
    {
        public const string Message = "The connection was lost";

        long written;
        bool failed;

        public bool IsDisposed { get; private set; }
        public int WritesAfterFailure { get; private set; }

        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => throw new NotSupportedException();

        public override long Position
        {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }

        void Add(int count)
        {
            if (failed)
            {
                WritesAfterFailure++;
            }

            written += count;
            if (written > failAfter)
            {
                failed = true;
                throw new IOException(Message);
            }
        }

        public override void Write(byte[] buffer, int offset, int count) =>
            Add(count);

        public override ValueTask WriteAsync(ReadOnlyMemory<byte> buffer, Cancel cancel = default)
        {
            if (cancel.IsCancellationRequested)
            {
                failed = true;
                return ValueTask.FromCanceled(cancel);
            }

            Add(buffer.Length);
            return ValueTask.CompletedTask;
        }

        public override void Flush()
        {
        }

        public override int Read(byte[] buffer, int offset, int count) =>
            throw new NotSupportedException();

        public override long Seek(long offset, SeekOrigin origin) =>
            throw new NotSupportedException();

        public override void SetLength(long value) =>
            throw new NotSupportedException();

        protected override void Dispose(bool disposing)
        {
            IsDisposed = true;
            base.Dispose(disposing);
        }
    }
}
