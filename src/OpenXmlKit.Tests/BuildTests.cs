using OpenXmlKit.Word;

public class BuildTests
{
    [Test]
    public void EmptyDocumentIsValid()
    {
        using var document = Document.Create();
        DocumentAssert.IsValid(document);
    }

    [Test]
    public async Task ParagraphsAndRuns()
    {
        using var document = Document.Create();
        document.Body
            .Paragraph("Plain text.")
            .AddParagraph(
                _ => _
                    .Append("Bold ", font => font.Bold = true)
                    .Append("and italic ", font => font.Italic = true)
                    .Append("and coloured.", font => font.Color = Color.Parse("#C00000")));

        DocumentAssert.IsValid(document);
        using var read = DocumentAssert.Read(document);
        await Assert.That(read.Body.Text).IsEqualTo("Plain text.\nBold and italic and coloured.");
    }

    [Test]
    public async Task NewlinesBecomeBreaksAndTabsBecomeTabs()
    {
        using var document = Document.Create();
        document.Body.Paragraph("first\nsecond\tindented");

        var xml = DocumentAssert.MainPartXml(document);
        DocumentAssert.IsValid(document);

        // Word ignores both characters inside a text element, so a value carrying its own line
        // breaks would otherwise run together on one line.
        await Assert.That(xml).Contains("<w:br />");
        await Assert.That(xml).Contains("<w:tab />");
        using var read = DocumentAssert.Read(document);
        await Assert.That(read.Body.Text).IsEqualTo("first\nsecond\tindented");
    }

    [Test]
    public async Task WhitespaceIsPreserved()
    {
        using var document = Document.Create();
        document.Body.Paragraph("  leading and trailing  ");

        DocumentAssert.IsValid(document);
        await Assert.That(DocumentAssert.MainPartXml(document)).Contains("xml:space=\"preserve\"");
    }

    [Test]
    public async Task ToggleOffCancelsAnInheritedStyle()
    {
        using var document = Document.Create();
        var paragraph = document.Body.AddParagraph();
        paragraph.AddRun("not bold").Font.Bold = Toggle.Off;

        var xml = DocumentAssert.MainPartXml(document);
        DocumentAssert.IsValid(document);

        // The point of the three-state toggle: an explicit off has to reach the file, or a run in a
        // bold style can never be un-bolded.
        await Assert.That(xml).Contains("<w:b w:val=\"false\" />");
    }

    [Test]
    public async Task ToggleInheritWritesNothing()
    {
        using var document = Document.Create();
        document.Body.AddParagraph().AddRun("plain");

        var xml = DocumentAssert.MainPartXml(document);
        DocumentAssert.IsValid(document);

        await Assert.That(xml).DoesNotContain("<w:b ");
        await Assert.That(xml).DoesNotContain("<w:b/");
        await Assert.That(xml).DoesNotContain("<w:rPr");
    }

    [Test]
    public async Task FontSizeIsWrittenInHalfPoints()
    {
        using var document = Document.Create();
        document.Body.AddParagraph().AddRun("twelve point").Font.Size = 12;

        DocumentAssert.IsValid(document);
        await Assert.That(DocumentAssert.MainPartXml(document)).Contains("<w:sz w:val=\"24\" />");
    }

    [Test]
    public async Task BorderWidthIsWrittenInEighthsOfAPoint()
    {
        using var document = Document.Create();
        document.Body.AddTable(
            _ => _
                .Borders(BorderStyle.Single, Length.FromPoints(0.5))
                .Row("one"));

        DocumentAssert.IsValid(document);
        // Half a point is four eighths — the same attribute name as font size, a different unit.
        await Assert.That(DocumentAssert.MainPartXml(document)).Contains("w:sz=\"4\"");
    }

    [Test]
    public async Task TableWithPercentageWidths()
    {
        using var document = Document.Create();
        document.Body.AddTable(
            _ => _
                .Width(Width.Percent(100))
                .Row(
                    row => row
                        .Cell(Width.Percent(22), "Source")
                        .Cell(Width.Percent(78), "Budget paper 2")));

        var xml = DocumentAssert.MainPartXml(document);
        DocumentAssert.IsValid(document);

        // Word encodes a percentage as fiftieths of a percent.
        await Assert.That(xml).Contains("w:w=\"5000\" w:type=\"pct\"");
        await Assert.That(xml).Contains("w:w=\"1100\" w:type=\"pct\"");
    }

    [Test]
    public async Task TableGridIsWrittenEvenWithoutDeclaredWidths()
    {
        using var document = Document.Create();
        document.Body.AddTable(_ => _.Row("a", "b", "c"));

        var xml = DocumentAssert.MainPartXml(document);
        DocumentAssert.IsValid(document);

        // A grid narrower than a row makes Word drop the surplus cells, so one column per cell is
        // written whether or not any widths were declared.
        await Assert.That(Regex.Matches(xml, "<w:gridCol").Count).IsEqualTo(3);
    }

    [Test]
    public async Task TableCellShadingAndSpans()
    {
        using var document = Document.Create();
        document.Body.AddTable(
            _ => _
                .Row(
                    row => row
                        .AddCell(_ => _.Background(Color.Parse("#E0E8F2")).Paragraph("shaded"))
                        .AddCell(_ => _.ColumnSpan(2).Paragraph("wide"))));

        var xml = DocumentAssert.MainPartXml(document);
        DocumentAssert.IsValid(document);

        await Assert.That(xml).Contains("w:fill=\"E0E8F2\"");
        await Assert.That(xml).Contains("<w:gridSpan w:val=\"2\" />");
    }

    [Test]
    public async Task HeaderRowRepeatsAcrossPages()
    {
        using var document = Document.Create();
        document.Body.AddTable(
            _ => _
                .HeaderRow("Name", "Value")
                .Row("a", "1"));

        var xml = DocumentAssert.MainPartXml(document);
        DocumentAssert.IsValid(document);

        await Assert.That(xml).Contains("<w:tblHeader");
    }

    [Test]
    public async Task BuiltInStylesAreSeededWithTheirDependencies()
    {
        using var document = Document.Create();
        document.Styles.EnsureBuiltIn(BuiltInStyle.TableGrid);
        document.Body.AddTable(_ => _.Style("TableGrid").Row("a"));

        var styles = DocumentAssert.PartXml(document, "styles");
        DocumentAssert.IsValid(document);

        await Assert.That(styles).IsNotNull();
        // TableGrid draws borders and nothing else; the cell padding comes from TableNormal, so
        // asking for one has to bring the other.
        await Assert.That(styles).Contains("w:styleId=\"TableGrid\"");
        await Assert.That(styles).Contains("w:styleId=\"TableNormal\"");
    }

    [Test]
    public async Task EnsureBuiltInLeavesAnExistingDefinitionAlone()
    {
        using var document = Document.Create();
        var mine = document.Styles.Add(StyleKind.Table, "TableGrid", "My Table Grid");
        document.Styles.EnsureBuiltIn(BuiltInStyle.TableGrid);

        await Assert.That(document.Styles["TableGrid"]!.Name).IsEqualTo("My Table Grid");
        await Assert.That(document.Styles["TableGrid"]).IsSameReferenceAs(mine);
        DocumentAssert.IsValid(document);
    }

    [Test]
    public async Task HeadingsCarryOutlineLevels()
    {
        using var document = Document.Create();
        document.Builder
            .Heading(1, "Delivery update")
            .Writeln("Body text.");

        var styles = DocumentAssert.PartXml(document, "styles");
        DocumentAssert.IsValid(document);

        await Assert.That(DocumentAssert.MainPartXml(document)).Contains("<w:pStyle w:val=\"Heading1\" />");
        // Level 0, because Word counts outline levels from zero. This is what puts a heading in the
        // navigation pane and in a generated table of contents.
        await Assert.That(styles).Contains("<w:outlineLvl w:val=\"0\" />");
    }

    [Test]
    public async Task NumberedAndBulletedLists()
    {
        using var document = Document.Create();
        var numbered = document.Numbering.AddNumbered();
        var bullets = document.Numbering.AddBullet();

        var builder = document.Builder;
        builder.ListItem(numbered);
        builder.Writeln("first");
        builder.Writeln("second");
        builder.ListItem(bullets);
        builder.Writeln("a bullet");
        builder.EndList();
        builder.Writeln("back to prose");

        var numbering = DocumentAssert.PartXml(document, "numbering");
        DocumentAssert.IsValid(document);

        await Assert.That(numbering).IsNotNull();
        await Assert.That(numbered.NumberingId).IsNotEqualTo(bullets.NumberingId);
        await Assert.That(DocumentAssert.MainPartXml(document)).Contains("<w:numPr>");
    }

    [Test]
    public async Task RestartedListSharesAppearanceButNotCounting()
    {
        using var document = Document.Create();
        var first = document.Numbering.AddNumbered();
        var second = document.Numbering.Restart(first);

        document.Builder.ListItem(first).Writeln("one");
        document.Builder.ListItem(second).Writeln("one again");

        DocumentAssert.IsValid(document);
        var numbering = DocumentAssert.PartXml(document, "numbering")!;

        await Assert.That(second.NumberingId).IsNotEqualTo(first.NumberingId);
        // One appearance, two instances: the numbering belongs to the instance, so the second list
        // counts from the start while looking identical.
        await Assert.That(Regex.Matches(numbering, "<w:abstractNum ").Count).IsEqualTo(1);
        await Assert.That(Regex.Matches(numbering, "<w:num ").Count).IsEqualTo(2);
    }

    [Test]
    public async Task PageSetupAndLandscapeSection()
    {
        using var document = Document.Create();
        document.Body.Section.PageSetup.SetA4();
        document.Body.Section.PageSetup.SetMargins(Length.FromCentimeters(2));
        document.Body.Paragraph("Portrait.");

        var landscape = document.Body.AddSection();
        landscape.PageSetup.SetA4(PageOrientation.Landscape);
        document.Body.Paragraph("Landscape.");

        var xml = DocumentAssert.MainPartXml(document);
        DocumentAssert.IsValid(document);

        await Assert.That(xml).Contains("w:orient=\"landscape\"");
        // A4 portrait is 11906 x 16838 twips; landscape is the same numbers the other way round,
        // because Word takes the measurements literally rather than reading the flag.
        await Assert.That(xml).Contains("w:w=\"11906\" w:h=\"16838\"");
        await Assert.That(xml).Contains("w:w=\"16838\" w:h=\"11906\"");
    }

    [Test]
    public async Task HeaderReferencesLeadSectionProperties()
    {
        using var document = Document.Create();
        document.Body.Section.PageSetup.SetA4();
        document.Body.Section.AddHeader().Paragraph("OFFICIAL");
        document.Body.Section.AddFooter().Paragraph("Page");
        document.Body.Paragraph("Body.");

        var xml = DocumentAssert.MainPartXml(document);
        DocumentAssert.IsValid(document);

        // Word repairs a document whose sectPr states page size before its header and footer
        // references, and repairing drops the headers.
        var sectionStart = xml.IndexOf("<w:sectPr", StringComparison.Ordinal);
        var headerAt = xml.IndexOf("<w:headerReference", sectionStart, StringComparison.Ordinal);
        var pageSizeAt = xml.IndexOf("<w:pgSz", sectionStart, StringComparison.Ordinal);
        await Assert.That(headerAt).IsGreaterThan(-1);
        await Assert.That(headerAt).IsLessThan(pageSizeAt);
    }

    [Test]
    public async Task FirstPageHeaderSetsTheFlagThatMakesItShow()
    {
        using var document = Document.Create();
        document.Body.Section.AddHeader(HeaderFooterKind.First).Paragraph("Cover");
        document.Body.Paragraph("Body.");

        DocumentAssert.IsValid(document);
        // Without titlePg the header is stored and never rendered, which is a silent failure worth
        // not leaving to the caller.
        await Assert.That(DocumentAssert.MainPartXml(document)).Contains("<w:titlePg />");
    }

    [Test]
    public async Task CursorBuilderAndNestedBuilderProduceTheSameTable()
    {
        using var nested = Document.Create();
        nested.Body.Append(
            Table.Create()
                .Width(Width.Percent(100))
                .Row(_ => _.Cell(Width.Percent(50), "a").Cell(Width.Percent(50), "b")));

        using var cursor = Document.Create();
        var builder = cursor.Builder;
        builder.CellFormat.Width = Width.Percent(50);
        using (builder.Table())
        {
            builder.TableFormat.Width = Width.Percent(100);
            using (builder.Row())
            {
                builder.InsertCell();
                builder.Write("a");
                builder.InsertCell();
                builder.Write("b");
            }
        }

        DocumentAssert.IsValid(nested);
        DocumentAssert.IsValid(cursor);

        using var readNested = DocumentAssert.Read(nested);
        using var readCursor = DocumentAssert.Read(cursor);
        await Assert.That(
                readCursor.Body.Tables.Single().Rows.Single().Cells.Select(_ => _.Text))
            .IsEquivalentTo(
                readNested.Body.Tables.Single().Rows.Single().Cells.Select(_ => _.Text),
                CollectionOrdering.Matching);
    }

    [Test]
    public async Task PushFormattingRestoresEverythingItSaved()
    {
        using var document = Document.Create();
        var builder = document.Builder;
        builder.Font.Bold = true;
        builder.ParagraphFormat.Alignment = ParagraphAlignment.Center;

        using (builder.PushFormatting())
        {
            builder.Font.Bold = false;
            builder.Font.Italic = true;
            builder.ParagraphFormat.Alignment = ParagraphAlignment.Right;
            builder.Writeln("inner");
        }

        builder.Writeln("outer");
        DocumentAssert.IsValid(document);

        await Assert.That(builder.Font.Bold.IsOn).IsTrue();
        await Assert.That(builder.Font.Italic.IsSet).IsFalse();
        await Assert.That(builder.ParagraphFormat.Alignment).IsEqualTo(ParagraphAlignment.Center);
    }

    [Test]
    public async Task SymbolCharacterDrawsACheckbox()
    {
        using var document = Document.Create();
        document.Body.AddParagraph().AddRun().AppendSymbol("Wingdings", '');

        DocumentAssert.IsValid(document);
        await Assert.That(DocumentAssert.MainPartXml(document)).Contains("w:font=\"Wingdings\"");
    }

    [Test]
    public async Task RawElementsCanBeAppended()
    {
        using var document = Document.Create();
        // The escape hatch: anything the library does not model is still reachable.
        document.Body.AddParagraph()
            .AppendElement(new W.Run(new W.Text("raw")));

        DocumentAssert.IsValid(document);
        using var read = DocumentAssert.Read(document);
        await Assert.That(read.Body.Text).IsEqualTo("raw");
    }

    [Test]
    public async Task BuiltTableCanBeHandedOverAsARawElement()
    {
        var table = Table.Create()
            .Width(Width.Percent(100))
            .Row("a", "b")
            .ToOpenXml();

        using var document = Document.Create();
        document.Body.AppendElement(table);

        DocumentAssert.IsValid(document);
        using var read = DocumentAssert.Read(document);
        await Assert.That(read.Body.Tables.Single().Rows.Single().Cells.Count()).IsEqualTo(2);
    }
}
