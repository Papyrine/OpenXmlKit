using DocumentFormat.OpenXml.Spreadsheet;
using Row = DocumentFormat.OpenXml.Spreadsheet.Row;

namespace OpenXmlKit.Streaming;

/// <summary>
/// A worksheet of a <see cref="StreamingSpreadsheetDocument"/> whose rows are written one at a time.
/// From <see cref="StreamingSpreadsheetDocument.StartWorksheet"/>.
/// </summary>
/// <remarks>
/// Everything but the rows comes from <see cref="WorksheetPart.Worksheet"/>. What goes after the rows,
/// such as merged cells, conditional formatting and page setup, is read by <see cref="CompleteAsync"/>,
/// so it can be added at any time before that. What goes before them, such as the column widths, is
/// written with the first row, unless the rows are held.
/// </remarks>
public sealed class StreamingWorksheet
{
    StreamingSpreadsheetDocument document;
    Worksheet worksheet;
    WorksheetXml xml;
    HeldRows? held;

    // Null until there is something to write, which is the first row or, where the rows are held, the
    // completion.
    Stream? entry;
    XmlWriter? writer;

    // What the part is left with once this has been completed.
    Worksheet? written;

    internal StreamingWorksheet(StreamingSpreadsheetDocument document, WorksheetPart part, bool holdRows)
    {
        this.document = document;
        Part = part;
        Uri = part.Uri;
        worksheet = part.Worksheet ??= new(new SheetData());
        xml = new(worksheet);
        HoldsRows = holdRows;
    }

    /// <summary>
    /// The part being written. Relationships and other parts can be added to it as usual, until the
    /// document is completed.
    /// </summary>
    public WorksheetPart Part { get; }

    // Kept, because the part cannot be asked for it once the document has been completed.
    internal Uri Uri { get; }
    internal bool HoldsRows { get; }

    /// <summary>
    /// Writes a row after the ones before it. The row is finished with once this returns, so it can be
    /// changed and written again. Rows the worksheet itself has come first.
    /// </summary>
    /// <exception cref="InvalidOperationException">
    /// The worksheet has been completed, or part of the document has failed.
    /// </exception>
    public async ValueTask WriteRowAsync(Row row, Cancel cancel = default)
    {
        ThrowIfCompleted();
        document.ThrowIfFinished();
        cancel.ThrowIfCancellationRequested();

        try
        {
            if (HoldsRows)
            {
                held ??= new(xml);
                held.Write(row);
                return;
            }

            if (writer == null)
            {
                await Start(cancel);
            }

            row.WriteTo(writer!);
            await document.Push(cancel);
        }
        catch
        {
            document.Fail();
            throw;
        }
    }

    /// <summary>
    /// Writes what is left of the worksheet. It is finished with after that, and
    /// <see cref="WorksheetPart.Worksheet"/> is replaced with an empty one.
    /// </summary>
    /// <exception cref="InvalidOperationException">
    /// The worksheet was changed in a place that had already been written, another worksheet is part
    /// way through being written, or part of the document has failed.
    /// </exception>
    public async Task CompleteAsync(Cancel cancel = default)
    {
        ThrowIfCompleted();
        document.ThrowIfFinished();
        cancel.ThrowIfCancellationRequested();

        if (HoldsRows)
        {
            document.Claim(this);
        }

        try
        {
            if (!ReferenceEquals(Part.Worksheet, worksheet))
            {
                throw new InvalidOperationException($"The worksheet of {Uri} was replaced while its rows were being written.");
            }

            if (writer == null)
            {
                await Start(cancel);
            }

            if (held is { IsEmpty: false })
            {
                HeldRows.CloseStartTag(writer!);
                using var rows = held.Read();
                await document.Copy(rows, entry!, cancel);
            }

            xml.WriteEnd(writer!);
            writer!.Dispose();
            entry!.Dispose();

            entry = null;
            held = null;
            Part.Worksheet = written = new(new SheetData());
            document.Release();
            await document.Push(cancel);
        }
        catch
        {
            document.Fail();
            throw;
        }
    }

    // Everything up to the first row that is not the worksheet's own.
    async Task Start(Cancel cancel)
    {
        entry = document.OpenEntry(Uri);
        writer = XmlWriter.Create(entry, OpenXmlPackageWriter.XmlSettings);
        xml.WriteStart(writer);
        foreach (var row in xml.ExistingRows)
        {
            row.WriteTo(writer);
            await document.Push(cancel);
        }
    }

    /// <summary>
    /// Checks that all of the worksheet is in the file.
    /// </summary>
    internal void ThrowIfNotWritten()
    {
        if (written == null)
        {
            throw new InvalidOperationException($"The worksheet of {Uri} was started and has not been completed.");
        }

        if (!ReferenceEquals(Part.Worksheet, written) ||
            written.HasAttributes ||
            written.ChildElements.Count != 1 ||
            written.FirstChild!.HasChildren)
        {
            throw new InvalidOperationException($"The worksheet of {Uri} was changed after it was completed, so the change is not in the file.");
        }
    }

    /// <summary>
    /// Gives back what the compression holds. Only for a document that has failed, where what is written
    /// goes nowhere.
    /// </summary>
    internal void Abandon()
    {
        entry?.Dispose();
        held?.Dispose();
    }

    void ThrowIfCompleted()
    {
        if (written != null)
        {
            throw new InvalidOperationException($"The worksheet of {Uri} has already been completed.");
        }
    }
}
