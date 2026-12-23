using DocumentFormat.OpenXml.Spreadsheet;

public class WorkbookBuilderTests
{
    [Test]
    public async Task RoundTrips()
    {
        using var stream = new MemoryStream();

        await using (var workbook = new StreamingWorkbookBuilder(stream, leaveOpen: true))
        {
            workbook.AddWorksheet(
                "Revenue",
                new(
                    new SheetData(
                        new Row(
                            new Cell {
                                InlineString = new(new Text("Q1")),
                                DataType = CellValues.InlineString },
                            new Cell {
                                CellValue = new("1000"),
                                DataType = CellValues.Number }))));

            workbook.AddWorksheet(
                "Expenses",
                new(
                    new SheetData(
                        new Row(
                            new Cell
                            {
                                InlineString = new(new Text("Rent")), DataType = CellValues.InlineString
                            },
                            new Cell
                            {
                                CellValue = new("500"),
                                DataType = CellValues.Number
                            }))));
        }

        stream.Position = 0;
        using var doc = SpreadsheetDocument.Open(stream, false);
        var sheets = doc.WorkbookPart!.Workbook!.Sheets!.Elements<Sheet>().ToList();

        using (Assert.Multiple())
        {
            await Assert.That(sheets).Count().IsEqualTo(2);
            await Assert.That(sheets[0].Name!.Value).IsEqualTo("Revenue");
            await Assert.That(sheets[1].Name!.Value).IsEqualTo("Expenses");
        }

        stream.Position = 0;
        await Verify(stream, extension: "xlsx");
    }

    [Test]
    public async Task AddAfterDispose_Throws()
    {
        using var stream = new MemoryStream();
        var workbook = new StreamingWorkbookBuilder(stream, leaveOpen: true);
        await workbook.DisposeAsync();

        Assert.ThrowsExactly<InvalidOperationException>(() =>
            workbook.AddWorksheet("Late", new(new SheetData())));
    }

    // Each of these is refused by Excel, with nothing to say that it was the name.
    [Test]
    [Arguments("")]
    [Arguments("a234567890b234567890c234567890d2")]
    [Arguments("a:b")]
    [Arguments("a\\b")]
    [Arguments("a/b")]
    [Arguments("a?b")]
    [Arguments("a*b")]
    [Arguments("a[b")]
    [Arguments("a]b")]
    [Arguments("'a")]
    [Arguments("a'")]
    [Arguments("a\u0001b")]
    public async Task NameExcelRefuses(string name)
    {
        using var stream = new MemoryStream();

        await using (var workbook = new StreamingWorkbookBuilder(stream, leaveOpen: true))
        {
            Assert.ThrowsExactly<ArgumentException>(() =>
                workbook.AddWorksheet(name, new(new SheetData())));

            // Refused before anything was written, so the workbook is still good.
            workbook.AddWorksheet("Good", new(new SheetData()));
        }

        await Assert.That(ReadNames(stream)).IsEquivalentTo(["Good"], CollectionOrdering.Matching);
    }

    [Test]
    [Arguments("a234567890b234567890c234567890d")]
    [Arguments("a'b")]
    [Arguments(" ")]
    [Arguments(" a ")]
    [Arguments("a\tb")]
    [Arguments("\U0001F600a34567890b234567890c234567890")]
    public async Task NameExcelAccepts(string name)
    {
        using var stream = new MemoryStream();

        await using (var workbook = new StreamingWorkbookBuilder(stream, leaveOpen: true))
        {
            workbook.AddWorksheet(name, new(new SheetData()));
        }

        await Assert.That(ReadNames(stream)).IsEquivalentTo([name], CollectionOrdering.Matching);
    }

    [Test]
    [Arguments("Revenue")]
    [Arguments("REVENUE")]
    public async Task RepeatedName(string name)
    {
        using var stream = new MemoryStream();

        await using (var workbook = new StreamingWorkbookBuilder(stream, leaveOpen: true))
        {
            workbook.AddWorksheet("Revenue", new(new SheetData()));
            await Assert.ThrowsExactlyAsync<ArgumentException>(() =>
                workbook.AddWorksheetAsync(name, new(new SheetData())));
        }

        await Assert.That(ReadNames(stream)).IsEquivalentTo(["Revenue"], CollectionOrdering.Matching);
    }

    [Test]
    [Arguments(false)]
    [Arguments(true)]
    public async Task NoWorksheets_GetsAnEmptyOne(bool async)
    {
        using var stream = new MemoryStream();
        var workbook = new StreamingWorkbookBuilder(stream, leaveOpen: true);

        if (async)
        {
            await workbook.DisposeAsync();
        }
        else
        {
            workbook.Dispose();
        }

        await Assert.That(ReadNames(stream)).IsEquivalentTo(["Sheet1"], CollectionOrdering.Matching);
    }

    static List<string> ReadNames(Stream stream)
    {
        stream.Position = 0;
        using var document = SpreadsheetDocument.Open(stream, false);
        return
        [
            .. document.WorkbookPart!.Workbook!.Sheets!
                .Elements<Sheet>()
                .Select(_ => _.Name!.Value!)
        ];
    }
}
