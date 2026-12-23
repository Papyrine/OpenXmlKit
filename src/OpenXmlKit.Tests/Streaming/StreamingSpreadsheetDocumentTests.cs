using DocumentFormat.OpenXml.Spreadsheet;

/// <summary>
/// Workbooks that are ordinary documents but for the rows of their worksheets.
/// </summary>
public class StreamingSpreadsheetDocumentTests
{
    const string main = "xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"";
    const string compatibility = "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" mc:Ignorable=\"x14ac\" xmlns:x14ac=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac\"";
    const string leading = "<sheetViews><sheetView workbookViewId=\"0\"/></sheetViews><cols><col min=\"1\" max=\"1\" width=\"20\" customWidth=\"1\"/></cols>";
    const string trailing = "<autoFilter ref=\"A1:B9\"/><mergeCells><mergeCell ref=\"A1:B1\"/></mergeCells>";
    const string row = "<row r=\"1\" x14ac:dyDescent=\"0.25\"><c r=\"A1\"><v>9</v></c></row>";

    // Enough that there is always something to write before the end.
    const int manyRows = 20_000;

    // The SDK decides what is right: the same workbook, with its rows in the tree, saved by it.
    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task SameAsSavingTheDocument(bool holdRows)
    {
        // Empty text is where a plain XmlWriter and the SDK's own differ.
        static IEnumerable<Row> RowsAndText() =>
            [..Rows(5), TextRow(""), TextRow("text")];

        using var expected = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(expected, SpreadsheetDocumentType.Workbook))
        {
            AddEverythingButRows(document);
            foreach (var part in document.WorkbookPart!.WorksheetParts)
            {
                part.Worksheet!.GetFirstChild<SheetData>()!.Append(RowsAndText());
            }
        }

        using var actual = new MemoryStream();
        await using (var streaming = new StreamingSpreadsheetDocument(actual, leaveOpen: true))
        {
            AddEverythingButRows(streaming.Document);
            foreach (var part in streaming.Document.WorkbookPart!.WorksheetParts)
            {
                await WriteRows(streaming.StartWorksheet(part, holdRows), RowsAndText());
            }

            await streaming.CompleteAsync();
        }

        var expectedEntries = await ReadEntries(expected);
        var actualEntries = await ReadEntries(actual);
        await Assert.That(actualEntries.Keys).IsEquivalentTo(expectedEntries.Keys);
        foreach (var (name, xml) in expectedEntries)
        {
            await Assert.That(actualEntries[name]).IsEqualTo(xml).Because(name);
        }

        // Proves the parts that only this type can write are in what was compared.
        await Assert.That(actualEntries.Keys).Contains("xl/styles.xml");
        await Assert.That(actualEntries.Keys).Contains("xl/worksheets/_rels/sheet1.xml.rels");

        actual.Position = 0;
        using var opened = SpreadsheetDocument.Open(actual, false);
        await Assert.That(new OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(opened).Select(_ => _.Description)).IsEmpty();
    }

    // Rows that are held are written outside the worksheet they end up in, so the namespaces they use
    // are what could go wrong.
    [Test]
    [MatrixDataSource]
    public async Task SameAsWritingTheWorksheetWhole(
        [Matrix(
            $"<worksheet {main}/>",
            $"<worksheet {main}><sheetData/></worksheet>",
            $"<worksheet {main} {compatibility}>{leading}{trailing}</worksheet>",
            $"<worksheet {main} {compatibility}>{leading}<sheetData>{row}</sheetData>{trailing}</worksheet>",
            "<x:worksheet xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><x:sheetData/></x:worksheet>")]
        string xml,
        [Matrix(false, true)] bool holdRows,
        [Matrix(0, 3)] int count)
    {
        var whole = new Worksheet(xml);
        var sheetData = whole.GetFirstChild<SheetData>();
        if (sheetData == null)
        {
            sheetData = new();
            whole.AddChild(sheetData);
        }

        sheetData.Append(RowsWithAnotherNamespace(count));
        using var stream = new MemoryStream();
        await using (var workbook = new StreamingWorkbookBuilder(stream, leaveOpen: true))
        {
            // Written by the SDK, since it has all its rows.
            workbook.AddWorksheet("Sheet1", whole);
        }

        var expected = (await ReadEntries(stream))["xl/worksheets/sheet1.xml"];

        await Assert.That(await WriteSheet(new(xml), RowsWithAnotherNamespace(count), holdRows)).IsEqualTo(expected);
    }

    // What holding is for.
    [Test]
    public async Task HeldRows_ColumnsAddedAfterTheRows()
    {
        using var stream = new MemoryStream();
        await using (var streaming = new StreamingSpreadsheetDocument(stream, leaveOpen: true))
        {
            var part = AddWorksheet(streaming.Document);
            var worksheet = streaming.StartWorksheet(part, holdRows: true);
            await worksheet.WriteRowAsync(TextRow("wide"));
            part.Worksheet!.InsertAt(
                new Columns(
                    new Column
                    {
                        Min = 1,
                        Max = 1,
                        Width = 42,
                        CustomWidth = true
                    }),
                0);
            await worksheet.CompleteAsync();
            await streaming.CompleteAsync();
        }

        var read = ReadWorksheets(stream).Single();
        await Assert.That(read.GetFirstChild<Columns>()!.GetFirstChild<Column>()!.Width!.Value).IsEqualTo(42);
        await Assert.That(read.InnerText).IsEqualTo("wide");
    }

    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task ElementsAddedAfterTheRows(bool holdRows)
    {
        using var stream = new MemoryStream();
        await using (var streaming = new StreamingSpreadsheetDocument(stream, leaveOpen: true))
        {
            var part = AddWorksheet(streaming.Document);
            var worksheet = streaming.StartWorksheet(part, holdRows);
            await worksheet.WriteRowAsync(TextRow("a"));
            part.Worksheet!.Append(
                new AutoFilter
                {
                    Reference = "A1:A1"
                });
            await worksheet.CompleteAsync();
            await streaming.CompleteAsync();
        }

        await Assert.That(ReadWorksheets(stream).Single().GetFirstChild<AutoFilter>()!.Reference!.Value).IsEqualTo("A1:A1");
    }

    [Test]
    public async Task RowsAreSentAsTheyAreWritten()
    {
        using var stream = new MemoryStream();
        await using var streaming = new StreamingSpreadsheetDocument(stream, leaveOpen: true, bufferSize: 1024);
        var worksheet = streaming.StartWorksheet(AddWorksheet(streaming.Document));

        var lengths = new List<long>();
        foreach (var item in Rows(manyRows))
        {
            await worksheet.WriteRowAsync(item);
            lengths.Add(stream.Length);
        }

        await Assert.That(lengths[manyRows / 2]).IsGreaterThan(0);
        await Assert.That(lengths[^1]).IsGreaterThan(lengths[manyRows / 2]);
    }

    [Test]
    [MatrixDataSource]
    public async Task NothingIsWrittenSynchronously(
        [Matrix(0, 1024, OpenXmlPackageWriter.DefaultBufferSize)] int bufferSize,
        [Matrix(false, true)] bool holdRows)
    {
        using var stream = new MemoryStream();
        var tracker = new SyncAsyncTrackingStream(stream);

        await using (var streaming = new StreamingSpreadsheetDocument(tracker, leaveOpen: true, bufferSize))
        {
            // Its rows are in the worksheet itself.
            var whole = AddWorksheet(streaming.Document);
            whole.Worksheet!.GetFirstChild<SheetData>()!.Append(Rows(manyRows));
            await streaming.StartWorksheet(whole, holdRows).CompleteAsync();

            await WriteRows(streaming.StartWorksheet(AddWorksheet(streaming.Document), holdRows), Rows(manyRows));

            // Left to be copied with the rest of the document.
            AddWorksheet(streaming.Document).Worksheet!.GetFirstChild<SheetData>()!.Append(Rows(manyRows));
            await streaming.CompleteAsync();
        }

        await Assert.That(tracker.SyncWriteCalls).IsZero();
        await Assert.That(ReadWorksheets(stream).Select(_ => _.Descendants<Row>().Count())).IsEquivalentTo([manyRows, manyRows, manyRows], CollectionOrdering.Matching);
    }

    [Test]
    public async Task HeldWorksheets_CanBeWrittenTogether()
    {
        using var stream = new MemoryStream();
        await using (var streaming = new StreamingSpreadsheetDocument(stream, leaveOpen: true))
        {
            var first = streaming.StartWorksheet(AddWorksheet(streaming.Document), holdRows: true);
            var second = streaming.StartWorksheet(AddWorksheet(streaming.Document), holdRows: true);
            var third = streaming.StartWorksheet(AddWorksheet(streaming.Document));
            for (var i = 0; i < 3; i++)
            {
                await first.WriteRowAsync(TextRow("a"));
                await second.WriteRowAsync(TextRow("b"));
                await third.WriteRowAsync(TextRow("c"));
            }

            // Neither of these is started, so the document is still good.
            await Assert.ThrowsExactlyAsync<InvalidOperationException>(() => first.CompleteAsync());
            Assert.ThrowsExactly<InvalidOperationException>(() => streaming.StartWorksheet(AddWorksheet(streaming.Document)));

            await third.CompleteAsync();
            await second.CompleteAsync();
            await first.CompleteAsync();
            await streaming.CompleteAsync();
        }

        await Assert.That(ReadWorksheets(stream).Select(_ => _.InnerText)).IsEquivalentTo(["aaa", "bbb", "ccc", ""], CollectionOrdering.Matching);
    }

    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task OneRowUsedForAll(bool holdRows)
    {
        using var stream = new MemoryStream();
        await using (var streaming = new StreamingSpreadsheetDocument(stream, leaveOpen: true))
        {
            var worksheet = streaming.StartWorksheet(AddWorksheet(streaming.Document), holdRows);
            var value = new CellValue();
            var reused = new Row(new Cell(value));
            for (var i = 0; i < 3; i++)
            {
                value.Text = i.ToString(CultureInfo.InvariantCulture);
                await worksheet.WriteRowAsync(reused);
            }

            await worksheet.CompleteAsync();
            await streaming.CompleteAsync();
        }

        await Assert.That(ReadWorksheets(stream).Single().InnerText).IsEqualTo("012");
    }

    [Test]
    public async Task PartWithNoWorksheet()
    {
        using var stream = new MemoryStream();
        await using (var streaming = new StreamingSpreadsheetDocument(stream, leaveOpen: true))
        {
            var part = AddWorksheet(streaming.Document, null);
            await WriteRows(streaming.StartWorksheet(part), [TextRow("a")]);
            await streaming.CompleteAsync();
        }

        await Assert.That(ReadWorksheets(stream).Single().InnerText).IsEqualTo("a");
    }

    // As SpreadsheetDocument.Create does. What was longer than the workbook would otherwise be left on
    // the end of it.
    [Test]
    public async Task ReplacesWhatTheStreamHolds()
    {
        using var stream = new MemoryStream();
        stream.Write(new byte[1_000_000]);

        await using (var streaming = new StreamingSpreadsheetDocument(stream, leaveOpen: true))
        {
            await WriteRows(streaming.StartWorksheet(AddWorksheet(streaming.Document)), [TextRow("a")]);
            await streaming.CompleteAsync();
        }

        await Assert.That(stream.Length).IsLessThan(100_000);
        await Assert.That(ReadWorksheets(stream).Single().InnerText).IsEqualTo("a");
    }

    [Test]
    public async Task FailureBeforeAnythingIsWritten_LeavesTheStreamAlone()
    {
        using var stream = new MemoryStream();
        stream.Write([1, 2, 3]);

        await Assert.ThrowsExactlyAsync<IOException>(async () =>
        {
            await using var streaming = new StreamingSpreadsheetDocument(stream, leaveOpen: true);
            await WriteRows(streaming.StartWorksheet(AddWorksheet(streaming.Document), holdRows: true), RowsThatThrow());
            await streaming.CompleteAsync();
        });

        await Assert.That(stream.ToArray()).IsEquivalentTo(new byte[] {1, 2, 3}, CollectionOrdering.Matching);
    }

    // The type cannot see the exception, only that it is disposed without having been completed.
    [Test]
    public async Task FailurePartWay_DoesNotFinishTheFile()
    {
        using var stream = new MemoryStream();
        var written = 0L;

        var exception = await Assert.ThrowsExactlyAsync<IOException>(async () =>
        {
            await using var streaming = new StreamingSpreadsheetDocument(stream, leaveOpen: true, bufferSize: 1024);
            // Cannot be saved, and must not take the place of the exception that is on its way.
            streaming.Document.AddWorkbookPart().Workbook = new(new DefinedNames(new DefinedName("\u0001")));
            try
            {
                await WriteRows(streaming.StartWorksheet(streaming.Document.WorkbookPart!.AddNewPart<WorksheetPart>()), RowsThatThrow());
            }
            finally
            {
                written = stream.Length;
            }
        });

        await Assert.That(exception!.Message).IsEqualTo("The query failed");
        await Assert.That(written).IsGreaterThan(0);
        await Assert.That(stream.Length).IsEqualTo(written);
        await Assert.That(() => new ZipArchive(stream)).ThrowsExactly<InvalidDataException>();
    }

    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task RowThatCannotBeWritten(bool holdRows)
    {
        using var stream = new MemoryStream();
        await using var streaming = new StreamingSpreadsheetDocument(stream);
        var worksheet = streaming.StartWorksheet(AddWorksheet(streaming.Document), holdRows);

        await Assert.ThrowsExactlyAsync<ArgumentException>(async () => await worksheet.WriteRowAsync(TextRow("bad\u0001")));

        // Half a row has been written, so there is nothing to carry on with.
        await Assert.ThrowsExactlyAsync<InvalidOperationException>(async () => await worksheet.WriteRowAsync(TextRow("good")));
        await Assert.ThrowsExactlyAsync<InvalidOperationException>(() => worksheet.CompleteAsync());
        await Assert.ThrowsExactlyAsync<InvalidOperationException>(() => streaming.CompleteAsync());
    }

    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task LeaveOpen(bool complete)
    {
        foreach (var leaveOpen in new[] {false, true})
        {
            using var stream = new MemoryStream();
            await using (var streaming = new StreamingSpreadsheetDocument(stream, leaveOpen))
            {
                if (complete)
                {
                    AddWorksheet(streaming.Document);
                    await streaming.CompleteAsync();
                }
            }

            await Assert.That(stream.CanWrite).IsEqualTo(leaveOpen);
        }
    }

    // Each of these would otherwise be a file with something missing from it.
    [Test]
    public async Task WorksheetNotCompleted()
    {
        await using var streaming = new StreamingSpreadsheetDocument(new MemoryStream());
        await streaming.StartWorksheet(AddWorksheet(streaming.Document)).WriteRowAsync(TextRow("a"));

        await AssertThrows(() => streaming.CompleteAsync(), "The worksheet of /xl/worksheets/sheet1.xml was started and has not been completed.");
    }

    [Test]
    public async Task ColumnsChangedAfterTheFirstRow()
    {
        await using var streaming = new StreamingSpreadsheetDocument(new MemoryStream());
        var part = AddWorksheet(streaming.Document);
        var worksheet = streaming.StartWorksheet(part);
        await worksheet.WriteRowAsync(TextRow("a"));
        part.Worksheet!.InsertAt(new Columns(new Column()), 0);

        await AssertThrows(() => worksheet.CompleteAsync(), "The worksheet was changed in a place that had already been written.");
    }

    [Test]
    public async Task RowsAddedToTheWorksheetItselfAfterTheFirstRow()
    {
        await using var streaming = new StreamingSpreadsheetDocument(new MemoryStream());
        var part = AddWorksheet(streaming.Document);
        var worksheet = streaming.StartWorksheet(part);
        await worksheet.WriteRowAsync(TextRow("a"));
        part.Worksheet!.GetFirstChild<SheetData>()!.Append(TextRow("b"));

        await AssertThrows(() => worksheet.CompleteAsync(), "The worksheet was changed in a place that had already been written.");
    }

    [Test]
    public async Task WorksheetReplacedAfterTheFirstRow()
    {
        await using var streaming = new StreamingSpreadsheetDocument(new MemoryStream());
        var part = AddWorksheet(streaming.Document);
        var worksheet = streaming.StartWorksheet(part);
        await worksheet.WriteRowAsync(TextRow("a"));
        part.Worksheet = new(new SheetData());

        await AssertThrows(() => worksheet.CompleteAsync(), "The worksheet of /xl/worksheets/sheet1.xml was replaced while its rows were being written.");
    }

    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task WorksheetChangedAfterItWasCompleted(bool replace)
    {
        await using var streaming = new StreamingSpreadsheetDocument(new MemoryStream());
        var part = AddWorksheet(streaming.Document);
        await streaming.StartWorksheet(part).CompleteAsync();
        if (replace)
        {
            part.Worksheet = new(new SheetData());
        }
        else
        {
            part.Worksheet!.Append(new MergeCells());
        }

        await AssertThrows(() => streaming.CompleteAsync(), "The worksheet of /xl/worksheets/sheet1.xml was changed after it was completed");
    }

    [Test]
    public async Task WorksheetDeletedAfterItWasCompleted()
    {
        await using var streaming = new StreamingSpreadsheetDocument(new MemoryStream());
        var part = AddWorksheet(streaming.Document);
        await streaming.StartWorksheet(part).CompleteAsync();
        streaming.Document.WorkbookPart!.DeletePart(part);

        await Assert.ThrowsExactlyAsync<InvalidOperationException>(() => streaming.CompleteAsync());
    }

    [Test]
    public async Task UsedOutOfOrder()
    {
        await using var streaming = new StreamingSpreadsheetDocument(new MemoryStream());
        await using var other = new StreamingSpreadsheetDocument(new MemoryStream());
        var part = AddWorksheet(streaming.Document);
        var worksheet = streaming.StartWorksheet(part);

        Assert.ThrowsExactly<ArgumentException>(() => streaming.StartWorksheet(AddWorksheet(other.Document)));
        Assert.ThrowsExactly<InvalidOperationException>(() => streaming.StartWorksheet(part));

        await worksheet.CompleteAsync();
        await AssertThrows(() => worksheet.CompleteAsync(), "The worksheet of /xl/worksheets/sheet1.xml has already been completed.");
        await AssertThrows(() => worksheet.WriteRowAsync(TextRow("a")).AsTask(), "The worksheet of /xl/worksheets/sheet1.xml has already been completed.");

        await streaming.CompleteAsync();
        await AssertThrows(() => streaming.CompleteAsync(), "The workbook has already been completed.");
        await AssertThrows(() => worksheet.CompleteAsync(), "The worksheet of /xl/worksheets/sheet1.xml has already been completed.");
    }

    [Test]
    public async Task CancelledBeforeItWrites()
    {
        var canceled = new Cancel(canceled: true);
        using var stream = new MemoryStream();
        await using (var streaming = new StreamingSpreadsheetDocument(stream, leaveOpen: true))
        {
            var worksheet = streaming.StartWorksheet(AddWorksheet(streaming.Document));
            await Assert.ThrowsAsync<OperationCanceledException>(async () => await worksheet.WriteRowAsync(TextRow("a"), canceled));
            await worksheet.WriteRowAsync(TextRow("b"), Cancel.None);
            await Assert.ThrowsAsync<OperationCanceledException>(() => worksheet.CompleteAsync(canceled));
            await worksheet.CompleteAsync(Cancel.None);
            await Assert.ThrowsAsync<OperationCanceledException>(() => streaming.CompleteAsync(canceled));
            await streaming.CompleteAsync(Cancel.None);
        }

        await Assert.That(ReadWorksheets(stream).Single().InnerText).IsEqualTo("b");
    }

    static async Task AssertThrows(Func<Task> action, string message)
    {
        var exception = await Assert.ThrowsExactlyAsync<InvalidOperationException>(action);
        await Assert.That(exception!.Message).StartsWith(message);
    }

    static async Task WriteRows(StreamingWorksheet worksheet, IEnumerable<Row> rows)
    {
        foreach (var item in rows)
        {
            await worksheet.WriteRowAsync(item);
        }

        await worksheet.CompleteAsync();
    }

    static WorksheetPart AddWorksheet(SpreadsheetDocument document) =>
        AddWorksheet(document, new(new SheetData()));

    static WorksheetPart AddWorksheet(SpreadsheetDocument document, Worksheet? worksheet)
    {
        var workbook = document.WorkbookPart;
        if (workbook == null)
        {
            workbook = document.AddWorkbookPart();
            workbook.Workbook = new(new Sheets());
        }

        var sheets = workbook.Workbook!.Sheets!;
        var number = (uint) sheets.Count() + 1;
        var part = workbook.AddNewPart<WorksheetPart>("rIdSheet" + number.ToString(CultureInfo.InvariantCulture));
        if (worksheet != null)
        {
            part.Worksheet = worksheet;
        }

        sheets.Append(
            new Sheet
            {
                Name = "Sheet" + number.ToString(CultureInfo.InvariantCulture),
                SheetId = number,
                Id = workbook.GetIdOfPart(part)
            });
        return part;
    }

    // Two worksheets, with what a workbook made only of worksheets cannot have: styles, a defined name,
    // and a worksheet with relationships.
    static void AddEverythingButRows(SpreadsheetDocument document)
    {
        var first = AddWorksheet(
            document,
            new(
                new Columns(
                    new Column
                    {
                        Min = 1,
                        Max = 1,
                        Width = 30,
                        CustomWidth = true
                    }),
                new SheetData(),
                new Hyperlinks(
                    new Hyperlink
                    {
                        Reference = "A1",
                        Id = "rIdLink"
                    })));
        first.AddHyperlinkRelationship(new("https://example.com"), true, "rIdLink");
        first.AddNewPart<WorksheetCommentsPart>("rIdComments").Comments = new(
            new Authors(new Author("Author")),
            new CommentList(
                new Comment(new CommentText(new Text("Note")))
                {
                    Reference = "A1",
                    AuthorId = 0
                }));
        AddWorksheet(document);

        var workbook = document.WorkbookPart!;
        document.ChangeIdOfPart(workbook, "rIdWorkbook");
        workbook.Workbook!.DefinedNames = new(
            new DefinedName("Sheet1!$A$1")
            {
                Name = "First"
            });
        workbook.AddNewPart<WorkbookStylesPart>("rIdStyles").Stylesheet = new(
            new Fonts(new Font()),
            new Fills(new Fill()),
            new Borders(new Border()),
            new CellFormats(
                new CellFormat(),
                new CellFormat
                {
                    NumberFormatId = 14,
                    ApplyNumberFormat = true
                }));
    }

    static Row TextRow(string text) =>
        new(
            new Cell
            {
                InlineString = new(new Text(text)),
                DataType = CellValues.InlineString
            });

    // Numbers that do not repeat, so that it is still large once compressed.
    static IEnumerable<Row> Rows(int count)
    {
        var random = new Random(1);
        for (var i = 0; i < count; i++)
        {
            yield return new(
                new Cell(new CellValue(random.NextInt64().ToString(CultureInfo.InvariantCulture)))
                {
                    StyleIndex = 1
                });
        }
    }

    // Uses a namespace that the worksheet may or may not declare.
    static IEnumerable<Row> RowsWithAnotherNamespace(int count)
    {
        for (var i = 0; i < count; i++)
        {
            yield return new(new Cell(new CellValue(i.ToString(CultureInfo.InvariantCulture))))
            {
                RowIndex = (uint) i + 2,
                DyDescent = 0.25
            };
        }
    }

    static IEnumerable<Row> RowsThatThrow()
    {
        foreach (var item in Rows(manyRows))
        {
            yield return item;
        }

        throw new IOException("The query failed");
    }

    static async Task<string> WriteSheet(Worksheet worksheet, IEnumerable<Row> rows, bool holdRows)
    {
        using var stream = new MemoryStream();
        await using (var streaming = new StreamingSpreadsheetDocument(stream, leaveOpen: true))
        {
            await WriteRows(streaming.StartWorksheet(AddWorksheet(streaming.Document, worksheet), holdRows), rows);
            await streaming.CompleteAsync();
        }

        var entries = await ReadEntries(stream);
        return entries["xl/worksheets/sheet1.xml"];
    }

    static List<Worksheet> ReadWorksheets(MemoryStream stream)
    {
        stream.Position = 0;
        using var document = SpreadsheetDocument.Open(stream, false);
        var workbook = document.WorkbookPart!;
        return workbook.Workbook!.Sheets!
            .Elements<Sheet>()
            .Select(_ => (Worksheet) ((WorksheetPart) workbook.GetPartById(_.Id!)).Worksheet!.CloneNode(true))
            .ToList();
    }

    static async Task<Dictionary<string, string>> ReadEntries(MemoryStream stream)
    {
        stream.Position = 0;
        await using var archive = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
        var entries = new Dictionary<string, string>();
        foreach (var entry in archive.Entries)
        {
            using var reader = new StreamReader(await entry.OpenAsync());
            entries.Add(entry.FullName, await reader.ReadToEndAsync());
        }

        return entries;
    }
}
