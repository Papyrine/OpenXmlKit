using DocumentFormat.OpenXml.Spreadsheet;
using OpenXmlKit.Streaming;

/// <summary>
/// A worksheet built whole and then written, against one whose rows are written as they are produced.
/// </summary>
/// <remarks>
/// Both create every row, so <c>Allocated</c> is much the same. What differs is how much of it is
/// alive at once, which shows in the Gen1 and Gen2 collections and in the time they take.
/// </remarks>
[MemoryDiagnoser]
public class WorksheetRowsBenchmarks
{
    const int columns = 10;

    [Params(1_000, 100_000)]
    public int Rows { get; set; }

    [Benchmark(Baseline = true)]
    public void Whole()
    {
        using var workbook = new StreamingWorkbookBuilder(new NonSeekableDiscardStream());
        workbook.AddWorksheet("Sheet1", new(new SheetData(BuildRows())));
    }

    [Benchmark]
    public void RowByRow()
    {
        using var workbook = new StreamingWorkbookBuilder(new NonSeekableDiscardStream());
        workbook.AddWorksheet("Sheet1", new(), BuildRows());
    }

    [Benchmark]
    public async Task RowByRowAsync()
    {
        await using var workbook = new StreamingWorkbookBuilder(new NonSeekableDiscardStream());
        await workbook.AddWorksheetAsync("Sheet1", new(), BuildRows().ToAsyncEnumerable());
    }

    IEnumerable<Row> BuildRows()
    {
        for (var index = 1; index <= Rows; index++)
        {
            var row = new Row
            {
                RowIndex = (uint) index
            };
            for (var column = 0; column < columns; column++)
            {
                row.AppendChild(
                    new Cell
                    {
                        CellValue = new(index * columns + column),
                        DataType = CellValues.Number
                    });
            }

            yield return row;
        }
    }
}
