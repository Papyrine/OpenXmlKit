using DocumentFormat.OpenXml.Spreadsheet;

/// <summary>
/// Worksheets whose rows are written as they are enumerated.
/// </summary>
public class WorksheetRowsTests
{
    const string main = "xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"";
    const string relationships = "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";
    const string compatibility = "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" mc:Ignorable=\"x14ac xr\" xmlns:x14ac=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac\" xmlns:xr=\"http://schemas.microsoft.com/office/spreadsheetml/2014/revision\"";
    const string leading = "<sheetPr><tabColor rgb=\"FFFF0000\"/></sheetPr><dimension ref=\"A1:B9\"/><sheetViews><sheetView workbookViewId=\"0\"/></sheetViews><sheetFormatPr defaultRowHeight=\"15\"/><cols><col min=\"1\" max=\"1\" width=\"20\" customWidth=\"1\"/></cols>";
    const string trailing = "<autoFilter ref=\"A1:B9\"/><mergeCells><mergeCell ref=\"A1:B1\"/></mergeCells><pageMargins left=\"1\" right=\"1\" top=\"1\" bottom=\"1\" header=\"0\" footer=\"0\"/>";

    // The SDK decides what is right: the same rows, put into the worksheet and written with it.
    [Test]
    [Arguments($"<worksheet {main}/>")]
    [Arguments($"<worksheet {main}>{leading}</worksheet>")]
    [Arguments($"<worksheet {main}>{trailing}</worksheet>")]
    [Arguments($"<worksheet {main}>{leading}{trailing}</worksheet>")]
    [Arguments($"<worksheet {main}><sheetData/></worksheet>")]
    [Arguments($"<worksheet {main}>{leading}<sheetData><row r=\"1\"><c r=\"A1\"><v>9</v></c></row></sheetData>{trailing}</worksheet>")]
    [Arguments($"<worksheet {main} {relationships} {compatibility} xr:uid=\"{{0}}\">{leading}<sheetData><row r=\"1\" x14ac:dyDescent=\"0.25\"/></sheetData>{trailing}<drawing r:id=\"rId1\"/><extLst><ext uri=\"a\"/></extLst></worksheet>")]
    public async Task SameAsWritingTheWorksheetWhole(string xml)
    {
        var whole = new Worksheet(xml);
        var sheetData = whole.GetFirstChild<SheetData>();
        if (sheetData == null)
        {
            sheetData = new();
            whole.AddChild(sheetData);
        }

        sheetData.Append(Rows(3));
        var expected = await WriteSheet(_ => _.AddWorksheet("Sheet", whole));

        var worksheet = new Worksheet(xml);
        var children = worksheet.Descendants().Count();
        var actual = await WriteSheet(_ => _.AddWorksheet("Sheet", worksheet, Rows(3)));
        var actualAsync = await WriteSheet(_ => _.AddWorksheetAsync("Sheet", worksheet, RowsAsync(3)));

        using (Assert.Multiple())
        {
            await Assert.That(actual).IsEqualTo(expected);
            await Assert.That(actualAsync).IsEqualTo(expected);
            await Assert.That(worksheet.Descendants().Count()).IsEqualTo(children);
        }
    }

    [Test]
    public async Task ElementsBuiltInCode()
    {
        var expected = await WriteSheet(_ => _.AddWorksheet("Sheet", new(new Columns(new Column()), new SheetData(Rows(3)), new MergeCells())));
        var actual = await WriteSheet(_ => _.AddWorksheet("Sheet", new(new Columns(new Column()), new MergeCells()), Rows(3)));

        await Assert.That(actual).IsEqualTo(expected);
    }

    // Compared with the SDK's own save, since every way of adding a worksheet could be wrong alike.
    [Test]
    public async Task EmptyText()
    {
        static Row[] Rows() =>
        [
            new(
                new Cell
                {
                    InlineString = new(new Text("")),
                    DataType = CellValues.InlineString
                })
        ];

        using var saved = new MemoryStream();
        new Worksheet(new SheetData(Rows())).Save(saved);
        var expected = Encoding.UTF8.GetString(saved.ToArray());

        var whole = await WriteSheet(_ => _.AddWorksheet("Sheet", new(new SheetData(Rows()))));
        var rows = await WriteSheet(_ => _.AddWorksheet("Sheet", new(), Rows()));
        var rowsAsync = await WriteSheet(_ => _.AddWorksheetAsync("Sheet", new(), Rows().ToAsyncEnumerable()));

        using (Assert.Multiple())
        {
            await Assert.That(expected).Contains("<x:t />");
            await Assert.That(whole).IsEqualTo(expected);
            await Assert.That(rows).IsEqualTo(expected);
            await Assert.That(rowsAsync).IsEqualTo(expected);
        }
    }

    // Which cells to merge, and how far a filter reaches, is often known only from the rows. These used
    // to be left out of the file, with nothing to say so.
    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task ElementsAddedWhileTheRowsAreEnumerated(bool async)
    {
        var expected = await WriteSheet(_ => _.AddWorksheet("Sheet", new(new Columns(new Column()), new SheetData(Rows(3)), new MergeCells())));

        var worksheet = new Worksheet(new Columns(new Column()));
        var actual = await WriteSheet(_ => AddWorksheet(_, worksheet, async, () => worksheet.Append(new MergeCells())));

        await Assert.That(actual).IsEqualTo(expected);
    }

    // Written before the first row, so it is too late to change them.
    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task ElementsBeforeTheRowsChangedWhileTheyAreEnumerated(bool async)
    {
        var column = new Column();

        var exception = await Assert.ThrowsExactlyAsync<InvalidOperationException>(() =>
            WriteSheet(_ => AddWorksheet(_, new(new Columns(column)), async, () => column.Width = 20)));

        await Assert.That(exception!.Message).StartsWith("The worksheet was changed in a place that had already been written.");
    }

    static Task AddWorksheet(StreamingWorkbookBuilder workbook, Worksheet worksheet, bool async, Action onLastRow)
    {
        if (async)
        {
            return workbook.AddWorksheetAsync("Sheet", worksheet, RowsAsync(3, OnRow));
        }

        workbook.AddWorksheet(
            "Sheet",
            worksheet,
            Rows(3).Select((row, index) =>
            {
                OnRow(index);
                return row;
            }));
        return Task.CompletedTask;

        void OnRow(int index)
        {
            if (index == 2)
            {
                onLastRow();
            }
        }
    }

    [Test]
    public async Task RowsAreWrittenAsTheyAreEnumerated()
    {
        using var stream = new MemoryStream();
        var lengths = new List<long>();

        await using (var workbook = new StreamingWorkbookBuilder(stream, leaveOpen: true, bufferSize: 1024))
        {
            workbook.AddWorksheet(
                "Sync",
                new(),
                Rows(20_000).Select(_ =>
                {
                    lengths.Add(stream.Length);
                    return _;
                }));
        }

        await Assert.That(lengths[10_000]).IsGreaterThan(0);
        await Assert.That(lengths[^1]).IsGreaterThan(lengths[10_000]);
    }

    [Test]
    public async Task RowsAreWrittenAsTheyArrive()
    {
        using var stream = new MemoryStream();
        var lengths = new List<long>();

        await using (var workbook = new StreamingWorkbookBuilder(stream, leaveOpen: true, bufferSize: 1024))
        {
            await workbook.AddWorksheetAsync("Async", new(), RowsAsync(20_000, _ => lengths.Add(stream.Length)));
        }

        await Assert.That(lengths[10_000]).IsGreaterThan(0);
        await Assert.That(lengths[^1]).IsGreaterThan(lengths[10_000]);
    }

    [Test]
    [Arguments(0)]
    [Arguments(1024)]
    [Arguments(OpenXmlPackageWriter.DefaultBufferSize)]
    public async Task NothingIsWrittenSynchronously(int bufferSize)
    {
        using var stream = new MemoryStream();
        var tracker = new SyncAsyncTrackingStream(stream);

        await using (var workbook = new StreamingWorkbookBuilder(tracker, leaveOpen: true, bufferSize: bufferSize))
        {
            await workbook.AddWorksheetAsync("First", new(), RowsAsync(20_000));
            await workbook.AddWorksheetAsync("Second", new(), RowsAsync(1));
        }

        await Assert.That(tracker.SyncWriteCalls).IsZero();
        stream.Position = 0;
        using var document = SpreadsheetDocument.Open(stream, false);
        var rows = document.WorkbookPart!.WorksheetParts.Sum(_ => _.Worksheet!.Descendants<Row>().Count());
        await Assert.That(rows).IsEqualTo(20_001);
    }

    // A row is finished with once the next is asked for, so one can be filled again and again.
    [Test]
    public async Task OneRowUsedForAll()
    {
        static IEnumerable<Row> Reused()
        {
            var value = new CellValue();
            var row = new Row(new Cell(value));
            for (var i = 0; i < 3; i++)
            {
                value.Text = i.ToString(CultureInfo.InvariantCulture);
                yield return row;
            }
        }

        var sheet = XDocument.Parse(await WriteSheet(_ => _.AddWorksheet("Sheet", new(), Reused())));

        await Assert.That(sheet.Descendants().Where(_ => _.Name.LocalName == "v").Select(_ => _.Value)).IsEquivalentTo(["0", "1", "2"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task NameRefused_RowsAreNotEnumerated()
    {
        using var stream = new MemoryStream();
        await using var workbook = new StreamingWorkbookBuilder(stream, leaveOpen: true);
        var enumerated = 0;

        Assert.ThrowsExactly<ArgumentException>(() =>
            workbook.AddWorksheet(
                "a/b",
                new(),
                Rows(1).Select(_ =>
                {
                    enumerated++;
                    return _;
                })));
        await Assert.ThrowsExactlyAsync<ArgumentException>(() =>
            workbook.AddWorksheetAsync("a/b", new(), RowsAsync(1, _ => enumerated++)));

        await Assert.That(enumerated).IsZero();
    }

    // Half a worksheet has been written by then, so there is no workbook to complete.
    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task RowsThatThrow(bool async)
    {
        using var stream = new MemoryStream();

        var exception = await Assert.ThrowsExactlyAsync<IOException>(async () =>
        {
            await using var workbook = new StreamingWorkbookBuilder(stream, leaveOpen: true, bufferSize: 1024);
            if (async)
            {
                await workbook.AddWorksheetAsync("Sheet", new(), RowsAsync(20_000, ThrowPartWay));
            }
            else
            {
                workbook.AddWorksheet(
                    "Sheet",
                    new(),
                    Rows(20_000).Select((row, index) =>
                    {
                        ThrowPartWay(index);
                        return row;
                    }));
            }
        });

        await Assert.That(exception!.Message).IsEqualTo("The query failed");
        stream.Position = 0;
        await Assert.That(() => new ZipArchive(stream)).ThrowsExactly<InvalidDataException>();
    }

    [Test]
    public async Task CancelledBeforeItStarts()
    {
        using var stream = new MemoryStream();

        await using (var workbook = new StreamingWorkbookBuilder(stream, leaveOpen: true))
        {
            await Assert.ThrowsAsync<OperationCanceledException>(() =>
                workbook.AddWorksheetAsync("Sheet", new(), RowsAsync(1), new(canceled: true)));

            // The name was not taken, and the workbook is still good.
            await workbook.AddWorksheetAsync("Sheet", new(), RowsAsync(2));
        }

        stream.Position = 0;
        using var document = SpreadsheetDocument.Open(stream, false);
        await Assert.That(document.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Row>().Count()).IsEqualTo(2);
    }

    // The rows are not given the token here, since that AddWorksheetAsync passes it on is what is
    // being tested.
    [Test]
    public async Task CancelledPartWay_ReachesTheRows()
    {
        using var stream = new MemoryStream();
        using var source = new CancelSource();
        await using var workbook = new StreamingWorkbookBuilder(stream, leaveOpen: true);
        var last = 0;

        await Assert.ThrowsAsync<OperationCanceledException>(() =>
            workbook.AddWorksheetAsync(
                "Sheet",
                new(),
                // ReSharper disable once MethodSupportsCancellation
                RowsAsync(
                    100,
                    index =>
                    {
                        last = index;
                        if (index == 10)
                        {
                            source.Cancel();
                        }
                    }),
                source.Token));

        await Assert.That(last).IsEqualTo(10);
    }

    static void ThrowPartWay(int index)
    {
        if (index == 10_000)
        {
            throw new IOException("The query failed");
        }
    }

    // Numbers that do not repeat, so that it is still large once compressed.
    static IEnumerable<Row> Rows(int count)
    {
        var random = new Random(1);
        for (var i = 0; i < count; i++)
        {
            yield return new(new Cell(new CellValue(random.NextInt64().ToString(CultureInfo.InvariantCulture))));
        }
    }

    static async IAsyncEnumerable<Row> RowsAsync(int count, Action<int>? action = null, [EnumeratorCancellation] Cancel cancel = default)
    {
        var index = 0;
        foreach (var row in Rows(count))
        {
            cancel.ThrowIfCancellationRequested();
            action?.Invoke(index++);
            await Task.Yield();
            yield return row;
        }
    }

    static Task<string> WriteSheet(Action<StreamingWorkbookBuilder> add) =>
        WriteSheet(_ =>
        {
            add(_);
            return Task.CompletedTask;
        });

    static async Task<string> WriteSheet(Func<StreamingWorkbookBuilder, Task> add)
    {
        using var stream = new MemoryStream();
        await using (var workbook = new StreamingWorkbookBuilder(stream, leaveOpen: true))
        {
            await add(workbook);
        }

        stream.Position = 0;
        await using var archive = new ZipArchive(stream);
        using var reader = new StreamReader(await archive.GetEntry("xl/worksheets/sheet1.xml")!.OpenAsync());
        return await reader.ReadToEndAsync();
    }
}
