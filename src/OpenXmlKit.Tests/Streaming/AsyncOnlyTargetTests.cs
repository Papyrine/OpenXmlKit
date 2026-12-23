using DocumentFormat.OpenXml.Presentation;
using DocumentFormat.OpenXml.Spreadsheet;

/// <summary>
/// Targets that refuse synchronous writes, which is what an ASP.NET Core response body does unless
/// told otherwise.
/// </summary>
public class AsyncOnlyTargetTests
{
    // Kept above what one buffer holds, so that something has to be written before dispose.
    const int paragraphs = 40_000;

    static Uri documentUri = new("/word/document.xml", UriKind.Relative);

    const string documentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";

    // Every part used to end in a synchronous flush, so not even this worked.
    [Test]
    public async Task SynchronousMethods_WhileItFitsInTheBuffer()
    {
        var target = new AsyncOnlyStream();

        await using (var builder = new StreamingWordDocumentBuilder(target))
        {
            builder.AddStyles(new());
            builder.WriteDocument(Document(1));
        }

        await AssertParagraphs(target, 1);
    }

    [Test]
    [Arguments(0)]
    [Arguments(1024)]
    [Arguments(OpenXmlPackageWriter.DefaultBufferSize)]
    public async Task Word(int bufferSize)
    {
        var target = new AsyncOnlyStream();

        await using (var builder = new StreamingWordDocumentBuilder(target, bufferSize: bufferSize))
        {
            var ids = new[]
            {
                await builder.AddStylesAsync(new()),
                await builder.AddNumberingAsync(new()),
                await builder.AddHeaderAsync(new(new W.Paragraph())),
                await builder.AddFooterAsync(new(new W.Paragraph()))
            };
            await Assert.That(ids).IsEquivalentTo(["rId1", "rId2", "rId3", "rId4"], CollectionOrdering.Matching);

            await builder.WriteDocumentAsync(Document(paragraphs));
        }

        await AssertParagraphs(target, paragraphs);
    }

    [Test]
    [Arguments(0)]
    [Arguments(1024)]
    [Arguments(OpenXmlPackageWriter.DefaultBufferSize)]
    public async Task Workbook(int bufferSize)
    {
        var target = new AsyncOnlyStream();

        await using (var builder = new StreamingWorkbookBuilder(target, bufferSize: bufferSize))
        {
            await builder.AddWorksheetAsync("First", Worksheet(paragraphs));
            await builder.AddWorksheetAsync("Second", Worksheet(1));
        }

        using var document = SpreadsheetDocument.Open(target.Written, false);
        var workbook = document.WorkbookPart!;
        var rows = workbook.Workbook!.Sheets!
            .Elements<Sheet>()
            .Select(_ => ((WorksheetPart) workbook.GetPartById(_.Id!)).Worksheet!.Descendants<Row>().Count());
        await Assert.That(rows).IsEquivalentTo([paragraphs, 1], CollectionOrdering.Matching);
    }

    [Test]
    [Arguments(0)]
    [Arguments(1024)]
    [Arguments(OpenXmlPackageWriter.DefaultBufferSize)]
    public async Task Presentation(int bufferSize)
    {
        var target = new AsyncOnlyStream();

        await using (var builder = new StreamingPresentationBuilder(target, bufferSize: bufferSize))
        {
            await builder.AddSlideAsync(new(new CommonSlideData()));
            await builder.AddSlideAsync(new(new CommonSlideData()));
        }

        using var document = PresentationDocument.Open(target.Written, false);
        await Assert.That(document.PresentationPart!.SlideParts.Count()).IsEqualTo(2);
    }

    // The main part is written by dispose, and with this many sheets it does not fit in the buffer.
    [Test]
    public async Task MainPartLargerThanTheBuffer()
    {
        var target = new AsyncOnlyStream();

        await using (var builder = new StreamingWorkbookBuilder(target, bufferSize: 256))
        {
            for (var i = 0; i < 100; i++)
            {
                await builder.AddWorksheetAsync("Sheet" + i.ToString(CultureInfo.InvariantCulture), Worksheet(1));
            }
        }

        using var document = SpreadsheetDocument.Open(target.Written, false);
        await Assert.That(document.WorkbookPart!.WorksheetParts.Count()).IsEqualTo(100);
    }

    [Test]
    public async Task PartEntry_FlushedAsItGoes()
    {
        var target = new AsyncOnlyStream();

        await using (var writer = StreamingDocument.CreateWord(target))
        {
            using var entry = writer.CreatePart(documentUri, documentType);
            using var xml = OpenXmlWriter.Create(entry.Stream, new UTF8Encoding(false));
            xml.WriteStartElement(new W.Document());
            xml.WriteStartElement(new W.Body());
            var random = new Random(1);
            for (var i = 0; i < paragraphs; i++)
            {
                xml.WriteElement(Paragraph(random));
                if (i % 1000 == 0)
                {
                    await writer.FlushAsync();
                }
            }

            xml.WriteEndElement();
            xml.WriteEndElement();
        }

        await AssertParagraphs(target, paragraphs);
    }

    // The target gets the same whole buffers it does from the synchronous methods.
    [Test]
    public async Task WritesAreTheSizeOfTheBuffer()
    {
        var target = new AsyncOnlyStream();

        await using (var writer = StreamingDocument.CreateWord(target, bufferSize: 1024))
        {
            await writer.WritePartAsync(documentUri, documentType, Document(paragraphs));
        }

        await Assert.That(target.Sizes.Count).IsGreaterThan(100);
        await Assert.That(target.Sizes.SkipLast(1).Distinct()).IsEquivalentTo([1024]);
    }

    [Test]
    public async Task WhatIsWrittenIsTheSame()
    {
        using var expected = new MemoryStream();
        await using (var writer = StreamingDocument.CreateWord(expected, leaveOpen: true))
        {
            writer.WritePart(documentUri, documentType, Document(paragraphs));
        }

        var target = new AsyncOnlyStream();
        await using (var writer = StreamingDocument.CreateWord(target))
        {
            await writer.WritePartAsync(documentUri, documentType, Document(paragraphs));
        }

        await Assert.That(await ReadEntries(target.Written)).IsEquivalentTo(await ReadEntries(expected), CollectionOrdering.Matching);
    }

    // Asked for before anything is written, so the package is still good.
    [Test]
    public async Task CancelledBeforeItStarts()
    {
        var target = new AsyncOnlyStream();

        await using (var builder = new StreamingWordDocumentBuilder(target))
        {
            await Assert.ThrowsAsync<OperationCanceledException>(() =>
                builder.WriteDocumentAsync(Document(1), new(canceled: true)));

            await builder.WriteDocumentAsync(Document(2));
        }

        await AssertParagraphs(target, 2);
    }

    [Test]
    public async Task RefusedPart_DoesNotFailThePackage()
    {
        var target = new AsyncOnlyStream();

        await using (var writer = StreamingDocument.CreateWord(target))
        {
            await writer.WritePartAsync(documentUri, documentType, Document(1));
            await Assert.ThrowsExactlyAsync<InvalidOperationException>(() =>
                writer.WritePartAsync(documentUri, documentType, Document(2)));
        }

        await AssertParagraphs(target, 1);
    }

    static async Task AssertParagraphs(AsyncOnlyStream target, int expected)
    {
        using var document = WordprocessingDocument.Open(target.Written, false);
        await Assert.That(document.MainDocumentPart!.Document!.Descendants<W.Paragraph>().Count()).IsEqualTo(expected);
    }

    static async Task<List<string>> ReadEntries(MemoryStream stream)
    {
        stream.Position = 0;
        using var archive = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
        var entries = new List<string>();
        foreach (var entry in archive.Entries)
        {
            using var reader = new StreamReader(await entry.OpenAsync());
            entries.Add(entry.FullName + await reader.ReadToEndAsync());
        }

        return entries;
    }

    static W.Document Document(int count)
    {
        var random = new Random(1);
        return new(new W.Body(Enumerable.Range(0, count).Select(_ => Paragraph(random))));
    }

    // Numbers that do not repeat, so that it is still large once compressed.
    static W.Paragraph Paragraph(Random random) =>
        new(new W.Run(new W.Text(random.NextInt64().ToString(CultureInfo.InvariantCulture))));

    static Worksheet Worksheet(int count)
    {
        var random = new Random(1);
        return new(
            new SheetData(
                Enumerable.Range(0, count)
                    .Select(_ => new Row(
                        new Cell(new CellValue(random.NextInt64().ToString(CultureInfo.InvariantCulture)))))));
    }

    class AsyncOnlyStream : Stream
    {
        MemoryStream written = new();

        public List<int> Sizes { get; } = [];

        public MemoryStream Written
        {
            get
            {
                written.Position = 0;
                return written;
            }
        }

        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => throw new NotSupportedException();

        public override long Position
        {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }

        public override void Write(byte[] buffer, int offset, int count) =>
            throw new InvalidOperationException("Synchronous operations are disallowed.");

        public override ValueTask WriteAsync(ReadOnlyMemory<byte> buffer, Cancel cancel = default)
        {
            Sizes.Add(buffer.Length);
            return written.WriteAsync(buffer, cancel);
        }

        public override void Flush() =>
            throw new InvalidOperationException("Synchronous operations are disallowed.");

        public override int Read(byte[] buffer, int offset, int count) =>
            throw new NotSupportedException();

        public override long Seek(long offset, SeekOrigin origin) =>
            throw new NotSupportedException();

        public override void SetLength(long value) =>
            throw new NotSupportedException();
    }
}
