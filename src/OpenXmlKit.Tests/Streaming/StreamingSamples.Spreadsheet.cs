using DocumentFormat.OpenXml.Spreadsheet;

public partial class StreamingSamples
{
    [Test]
    public void PartRelationships()
    {
        using var stream = new MemoryStream();
        using var writer = StreamingDocument.CreateSpreadsheet(stream, leaveOpen: true);

        #region part-relationships
        writer.WritePart(
            new("/xl/workbook.xml", UriKind.Relative),
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
            new Workbook(
                new Sheets(
                    new Sheet
                    {
                        Name = "Sheet1",
                        SheetId = 1,
                        Id = "rId1"
                    })),
            [
                new(
                    new("worksheets/sheet1.xml", UriKind.Relative),
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
                    id: "rId1")
            ]);
        #endregion

        writer.WritePart(
            new("/xl/worksheets/sheet1.xml", UriKind.Relative),
            "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
            new Worksheet(new SheetData()));
    }

    [Test]
    public async Task FlushBetweenParts()
    {
        using var stream = new MemoryStream();

        await using var writer = StreamingDocument.CreateSpreadsheet(stream, leaveOpen: true);

        #region flush-async
        // Write the worksheet, then push its bytes to the target stream
        // asynchronously before moving on to the next part. Useful at part
        // boundaries against remote sinks — the thread isn't blocked on
        // network I/O while the next part is being serialized.
        writer.WritePart(
            new("/xl/worksheets/sheet1.xml", UriKind.Relative),
            "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
            new Worksheet(new SheetData()));

        await writer.FlushAsync();

        writer.WritePart(
            new("/xl/workbook.xml", UriKind.Relative),
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
            new Workbook(
                new Sheets(new Sheet
                {
                    Name = "Sheet1",
                    SheetId = 1,
                    Id = "rId1"
                })),
            [
                new(
                    new("worksheets/sheet1.xml", UriKind.Relative),
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
                    id: "rId1"),
            ]);
        #endregion
    }

    [Test]
    public async Task WorkbookBuilderSample()
    {
        using var stream = new MemoryStream();

        #region workbook-builder
        await using var workbook = new StreamingWorkbookBuilder(stream, leaveOpen: true);

        workbook.AddWorksheet(
            "Revenue",
            new(
                new SheetData(
                    new Row(
                        new Cell
                        {
                            InlineString = new(new Text("Q1")),
                            DataType = CellValues.InlineString
                        },
                        new Cell
                        {
                            CellValue = new("1000"),
                            DataType = CellValues.Number
                        }),
                    new Row(
                        new Cell
                        {
                            InlineString = new(new Text("Q2")),
                            DataType = CellValues.InlineString
                        },
                        new Cell
                        {
                            CellValue = new("1200"),
                            DataType = CellValues.Number
                        }))));

        workbook.AddWorksheet(
            "Expenses",
            new(
                new SheetData(
                    new Row(
                        new Cell
                        {
                            InlineString = new(new Text("Rent")),
                            DataType = CellValues.InlineString
                        },
                        new Cell
                        {
                            CellValue = new("500"),
                            DataType = CellValues.Number
                        }))));

        // DisposeAsync (triggered by `await using`) writes xl/workbook.xml
        // referencing both sheets — no manual rId wiring.
        #endregion
    }

    [Test]
    public async Task WorksheetFromRows()
    {
        using var stream = new MemoryStream();

        #region worksheet-from-rows
        await using var workbook = new StreamingWorkbookBuilder(stream, leaveOpen: true);

        await workbook.AddWorksheetAsync(
            "Orders",
            // Everything but the rows.
            new(
                new Columns(
                    new Column
                    {
                        Min = 1,
                        Max = 1,
                        Width = 30,
                        CustomWidth = true
                    }),
                new AutoFilter
                {
                    Reference = "A1:B1"
                }),
            ReadOrders());
        #endregion
    }

    [Test]
    public async Task StreamingSpreadsheetDocumentSample()
    {
        using var stream = new MemoryStream();
        var cancel = Cancel.None;

        #region streaming-spreadsheet-document
        await using var streaming = new StreamingSpreadsheetDocument(stream, leaveOpen: true);

        // Everything but the rows is built with the Open XML SDK, as it would be for any workbook.
        var workbookPart = streaming.Document.AddWorkbookPart();
        var worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
        workbookPart.Workbook = new(
            new Sheets(
                new Sheet
                {
                    Name = "Orders",
                    SheetId = 1,
                    Id = workbookPart.GetIdOfPart(worksheetPart)
                }));
        workbookPart.AddNewPart<WorkbookStylesPart>().Stylesheet = BuildStylesheet();

        var worksheet = streaming.StartWorksheet(worksheetPart);
        var rowCount = 0;
        await foreach (var row in ReadOrders().WithCancellation(cancel))
        {
            await worksheet.WriteRowAsync(row, cancel);
            rowCount++;
        }

        // What goes after the rows can be added once they are written.
        worksheetPart.Worksheet!.Append(
            new AutoFilter
            {
                Reference = $"A1:B{rowCount}"
            });
        await worksheet.CompleteAsync(cancel);

        // Without this the file is not finished.
        await streaming.CompleteAsync(cancel);
        #endregion

        stream.Position = 0;
        using var document = SpreadsheetDocument.Open(stream, false);
        await Assert.That(new OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(document).Select(_ => _.Description)).IsEmpty();
        await Assert.That(document.WorkbookPart!.WorksheetParts.Single().Worksheet!.GetFirstChild<AutoFilter>()!.Reference!.Value).IsEqualTo("A1:B1");
    }

    [Test]
    public async Task HeldRows()
    {
        using var stream = new MemoryStream();
        await using var streaming = new StreamingSpreadsheetDocument(stream, leaveOpen: true);
        var workbookPart = streaming.Document.AddWorkbookPart();
        var worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
        workbookPart.Workbook = new(
            new Sheets(
                new Sheet
                {
                    Name = "Orders",
                    SheetId = 1,
                    Id = workbookPart.GetIdOfPart(worksheetPart)
                }));

        #region streaming-held-rows
        var worksheet = streaming.StartWorksheet(worksheetPart, holdRows: true);
        var longest = 0;
        await foreach (var row in ReadOrders())
        {
            longest = Math.Max(longest, row.GetFirstChild<Cell>()!.InnerText.Length);
            await worksheet.WriteRowAsync(row);
        }

        // Goes before the rows in the file.
        worksheetPart.Worksheet!.InsertAt(
            new Columns(
                new Column
                {
                    Min = 1,
                    Max = 1,
                    Width = longest + 2,
                    CustomWidth = true
                }),
            0);
        await worksheet.CompleteAsync();
        #endregion

        await streaming.CompleteAsync();

        stream.Position = 0;
        using var document = SpreadsheetDocument.Open(stream, false);
        await Assert.That(document.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Column>().Single().Width!.Value).IsEqualTo(6);
    }

    static Stylesheet BuildStylesheet() =>
        new(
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

    static async IAsyncEnumerable<Row> ReadOrders()
    {
        await Task.Yield();
        yield return new(
            new Cell
            {
                InlineString = new(new Text("Rent")),
                DataType = CellValues.InlineString
            },
            new Cell
            {
                CellValue = new("500"),
                DataType = CellValues.Number
            });
    }
}
