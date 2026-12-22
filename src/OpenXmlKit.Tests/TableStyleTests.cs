using OpenXmlKit.Word;

/// <summary>
/// Conditional table formatting — what makes a table style more than a set of borders.
/// </summary>
public class TableStyleTests
{
    [Test]
    public async Task ConditionalBlocksAreWrittenAndReadBack()
    {
        using var document = Document.Create();
        document.Styles.Add(
            StyleKind.Table,
            "Branded",
            "Branded",
            style =>
            {
                style.TableFormat.Borders.SetAll(BorderStyle.Single, Length.FromPoints(0.5));
                style.Conditional(
                    TableStyleArea.FirstRow,
                    _ =>
                    {
                        _.Font.Bold = true;
                        _.CellFormat.Shading.BackgroundColor = Color.FromRgb(0x223344);
                    });
                style.Conditional(
                    TableStyleArea.Band1Horizontal,
                    _ => _.CellFormat.Shading.BackgroundColor = Color.FromRgb(0xEEEEEE));
            });

        var bytes = DocumentAssert.IsValid(document);

        using var read = DocumentView.Open(bytes);
        var conditionals = read.Styles["Branded"]!.Value.ConditionalFormats.ToList();

        await Assert.That(conditionals.Select(_ => _.Area)).IsEquivalentTo([TableStyleArea.FirstRow, TableStyleArea.Band1Horizontal], CollectionOrdering.Matching);
        await Assert.That(conditionals[0].Font.Bold.IsOn).IsTrue();
        await Assert.That(conditionals[0].CellFormat.Shading.BackgroundColor).IsEqualTo(Color.FromRgb(0x223344));
        await Assert.That(conditionals[1].CellFormat.Shading.BackgroundColor).IsEqualTo(Color.FromRgb(0xEEEEEE));
    }

    [Test]
    public async Task AskingForTheSameAreaTwiceConfiguresTheSameBlock()
    {
        using var document = Document.Create();
        var style = document.Styles.Add(StyleKind.Table, "Branded");
        style.Conditional(TableStyleArea.FirstRow).Font.Bold = true;
        style.Conditional(TableStyleArea.FirstRow).Font.AllCaps = true;

        var bytes = DocumentAssert.IsValid(document);
        using var read = DocumentView.Open(bytes);

        var conditional = read.Styles["Branded"]!.Value.ConditionalFormats.Single();
        await Assert.That(conditional.Font.Bold.IsOn).IsTrue();
        await Assert.That(conditional.Font.AllCaps.IsOn).IsTrue();
    }

    [Test]
    public async Task TheCornerCellsMapToWordsCompassNames()
    {
        using var document = Document.Create();
        var style = document.Styles.Add(StyleKind.Table, "Corners");
        style.Conditional(TableStyleArea.TopLeftCell).Font.Bold = true;
        style.Conditional(TableStyleArea.BottomRightCell).Font.Italic = true;

        var xml = DocumentAssert.PartXml(document, "styles")!;
        await Assert.That(xml).Contains("w:type=\"nwCell\"");
        await Assert.That(xml).Contains("w:type=\"seCell\"");

        using var read = DocumentView.Open(document.ToArray());
        await Assert.That(
            read.Styles["Corners"]!.Value.ConditionalFormats.Select(_ => _.Area))
            .IsEquivalentTo([TableStyleArea.TopLeftCell, TableStyleArea.BottomRightCell], CollectionOrdering.Matching);
    }

    [Test]
    public async Task FormattingTheSchemaForbidsInAnOverrideThrows()
    {
        // Deliberately not disposed: writing the styles part is what detects this, and disposing
        // saves, so a using block would raise the same error a second time out of the teardown.
        var document = Document.Create();
        var style = document.Styles.Add(StyleKind.Table, "Branded");

        // A conditional block is CT_TcPrStyleOverride, which has no tcW: a width belongs to the
        // cell using the style, not to the style. Dropping it silently would leave a style that
        // does less than it says, so it is rejected instead.
        style.Conditional(TableStyleArea.FirstRow).CellFormat.Width = Width.Percent(50);

        var exception = Assert.ThrowsExactly<InvalidOperationException>(() => document.ToArray());
        await Assert.That(exception.Message).Contains("tcW");
    }

    [Test]
    public async Task ARunOverrideCannotNameAnotherStyle()
    {
        var document = Document.Create();
        var style = document.Styles.Add(StyleKind.Table, "Branded");
        style.Conditional(TableStyleArea.FirstRow).Font.StyleId = "Emphasis";

        var exception = Assert.ThrowsExactly<InvalidOperationException>(() => document.ToArray());
        await Assert.That(exception.Message).Contains("rStyle");
    }

    [Test]
    public async Task AStyleWithConditionalsKeepsItsTablePropertiesFirst()
    {
        using var document = Document.Create();
        var style = document.Styles.Add(StyleKind.Table, "Branded");
        style.Conditional(TableStyleArea.FirstRow).Font.Bold = true;
        style.TableFormat.Borders.SetAll(BorderStyle.Single);

        // tblPr precedes tblStylePr in CT_Style's sequence, and the two are written by separate
        // passes, so the order between them is the thing worth pinning.
        var xml = DocumentAssert.PartXml(document, "styles")!;
        await Assert.That(xml.IndexOf("<w:tblPr>", StringComparison.Ordinal)).IsLessThan(xml.IndexOf("<w:tblStylePr", StringComparison.Ordinal));
        DocumentAssert.IsValid(document);
    }
}
