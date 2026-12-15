/// <summary>
/// What a new document states about itself rather than leaving to whoever opens it.
/// </summary>
/// <remarks>
/// A styles part without <c>w:docDefaults</c> is laid out with whatever each viewer substitutes,
/// and a document without a settings part opens in Word 2007 compatibility mode. The values pinned
/// here are the ones Word 16 reported over COM for a document that states nothing — Calibri 12pt,
/// 8pt after, a 13.9pt multiple line — and for one that states these, which Word lays out the same.
/// </remarks>
[TestFixture]
public class NewDocumentTests
{
    public enum CreateOverload
    {
        InMemory,
        Stream,
        Path
    }

    [TestCase(CreateOverload.InMemory)]
    [TestCase(CreateOverload.Stream)]
    [TestCase(CreateOverload.Path)]
    public void EveryCreateOverloadStatesWordsDefaults(CreateOverload overload)
    {
        var bytes = Create(overload);
        DocumentAssert.IsValid(bytes);

        using var read = DocumentView.Open(bytes);
        var font = read.Styles.DefaultFont!;
        Assert.That(font.Name, Is.EqualTo("Calibri"));
        Assert.That(font.Size, Is.EqualTo(Length.FromPoints(12)));
        Assert.That(font.SizeComplexScript, Is.EqualTo(Length.FromPoints(12)));

        var paragraph = read.Styles.DefaultParagraphFormat!;
        Assert.That(paragraph.SpaceAfter, Is.EqualTo(Length.FromPoints(8)));
        Assert.That(paragraph.LineSpacingRule, Is.EqualTo(LineSpacingRule.Multiple));
        // Not 1.15: Word's line is 278/240, which is the 13.9pt it reports at 12pt.
        Assert.That(paragraph.LineSpacingMultiple, Is.EqualTo(278d / 240));
    }

    [TestCase(CreateOverload.InMemory)]
    [TestCase(CreateOverload.Stream)]
    [TestCase(CreateOverload.Path)]
    public void EveryCreateOverloadOpensInWord2013Mode(CreateOverload overload)
    {
        using var stream = new MemoryStream(Create(overload));
        using var package = WordprocessingDocument.Open(stream, false);
        var main = package.MainDocumentPart!;

        // Without it Word reports CompatibilityMode 12 and puts "Compatibility Mode" in the title
        // bar, with the layout and features newer than Word 2007 switched off.
        var setting = main.DocumentSettingsPart!.Settings!
            .GetFirstChild<W.Compatibility>()!
            .Elements<W.CompatibilitySetting>()
            .Single();
        Assert.That(setting.Name!.Value, Is.EqualTo(W.CompatSettingNameValues.CompatibilityMode));
        Assert.That(setting.Uri!.Value, Is.EqualTo("http://schemas.microsoft.com/office/word"));
        Assert.That(setting.Val!.Value, Is.EqualTo("15"));
    }

    [Test]
    public void EastAsianAndComplexScriptTextKeepsTheThemeFonts()
    {
        using var document = Document.Create();
        var styles = DocumentAssert.PartXml(document, "styles")!;

        // Word's fallback for those scripts is the theme's body fonts, not Calibri. Naming a face
        // would be a change: anything other than the theme reference moves Arabic, Hebrew and CJK
        // text to Times New Roman in Word.
        Assert.That(styles, Does.Contain("w:eastAsiaTheme=\"minorEastAsia\""));
        Assert.That(styles, Does.Contain("w:cstheme=\"minorBidi\""));
    }

    [Test]
    public void ContentInANewDocumentResolvesToTheDefaults()
    {
        using var document = Document.Create();
        document.Body.Paragraph("text");

        using var read = DocumentAssert.Read(document);
        var paragraph = read.Body.Paragraphs.Single();

        var font = read.Formatting.FontFor(paragraph.Runs.Single(), paragraph);
        Assert.That(font.Name, Is.EqualTo("Calibri"));
        Assert.That(font.Size, Is.EqualTo(Length.FromPoints(12)));

        var format = read.Formatting.FormatFor(paragraph);
        Assert.That(format.SpaceAfter, Is.EqualTo(Length.FromPoints(8)));
    }

    [Test]
    public void SetDefaultsReplacesTheFontHalfAndLeavesTheParagraphHalf()
    {
        using var document = Document.Create();
        document.Styles.SetDefaults(
            font =>
            {
                font.Name = "Times New Roman";
                font.Size = 11;
            });

        var bytes = DocumentAssert.IsValid(document);
        using var read = DocumentView.Open(bytes);

        var font = read.Styles.DefaultFont!;
        Assert.That(font.Name, Is.EqualTo("Times New Roman"));
        Assert.That(font.Size, Is.EqualTo(Length.FromPoints(11)));

        // Replaced outright rather than merged: what the caller did not state in the half they
        // gave is not carried over from Word's values.
        Assert.That(font.NameEastAsia, Is.Null);
        Assert.That(DocumentAssert.PartXml(document, "styles"), Does.Not.Contain("minorEastAsia"));

        var paragraph = read.Styles.DefaultParagraphFormat!;
        Assert.That(paragraph.SpaceAfter, Is.EqualTo(Length.FromPoints(8)));
        Assert.That(paragraph.LineSpacingMultiple, Is.EqualTo(278d / 240));
    }

    [Test]
    public void SetDefaultsReplacesTheParagraphHalfAndLeavesTheFontHalf()
    {
        using var document = Document.Create();
        document.Styles.SetDefaults(paragraph: _ => _.SpaceAfter = 0);

        var bytes = DocumentAssert.IsValid(document);
        using var read = DocumentView.Open(bytes);

        // Exactly what this call wrote before a new document stated any defaults, so a caller who
        // relied on it gets the single spacing they had rather than gaining Word's 1.16 line.
        var paragraph = read.Styles.DefaultParagraphFormat!;
        Assert.That(paragraph.SpaceAfter, Is.EqualTo(Length.Zero));
        Assert.That(paragraph.LineSpacingMultiple, Is.Null);
        Assert.That(paragraph.LineSpacingRule, Is.Null);

        var font = read.Styles.DefaultFont!;
        Assert.That(font.Name, Is.EqualTo("Calibri"));
        Assert.That(font.Size, Is.EqualTo(Length.FromPoints(12)));
    }

    [Test]
    public void SetDefaultsDoesNotDuplicateTheDefaultsElement()
    {
        using var document = Document.Create();
        document.Styles.SetDefaults(_ => _.Size = 10, _ => _.SpaceAfter = 0);
        document.Styles.EnsureBuiltIn(BuiltInStyle.Heading1);

        var styles = DocumentAssert.PartXml(document, "styles")!;
        Assert.That(Regex.Matches(styles, "<w:docDefaults>").Count, Is.EqualTo(1));
        // docDefaults leads the part, ahead of every style definition.
        Assert.That(
            styles.IndexOf("<w:docDefaults>", StringComparison.Ordinal),
            Is.LessThan(styles.IndexOf("<w:style ", StringComparison.Ordinal)));
        DocumentAssert.IsValid(document);
    }

    [Test]
    public void OpenForAppendLeavesTheDocumentsOwnDefaultsAndSettingsAlone()
    {
        // A template that states neither: what it says, or does not, is what the appended content
        // is meant to inherit, so appending to it must not write a new document's values in.
        using var document = Document.OpenForAppend(Template(null));
        document.Body.Paragraph("appended");

        using var stream = new MemoryStream(document.ToArray());
        using var package = WordprocessingDocument.Open(stream, false);
        var main = package.MainDocumentPart!;
        Assert.That(main.StyleDefinitionsPart, Is.Null);
        Assert.That(main.DocumentSettingsPart, Is.Null);
    }

    [Test]
    public void EvenPageHeadersGoAheadOfCompat()
    {
        using var document = Document.Create();
        document.Body.Section.AddHeader(HeaderFooterKind.Even).Paragraph("Even");
        document.Body.Paragraph("Body.");

        DocumentAssert.IsValid(document);

        // evenAndOddHeaders precedes compat in CT_Settings. Appended, it landed after the compat a
        // new document now carries, and the settings part was out of sequence.
        Assert.That(SettingsChildren(document), Is.EqualTo(["evenAndOddHeaders", "compat"]));
    }

    [Test]
    public void EvenPageHeadersInAnOpenedDocumentGoWhereTheSchemaSays()
    {
        var settings = new W.Settings();
        settings.AppendChild(
            new W.DefaultTabStop
            {
                Val = 720
            });
        settings.AppendChild(new W.Compatibility());
        settings.AppendChild(new W.Rsids());

        using var document = Document.OpenForAppend(Template(settings));
        document.Body.Section.AddHeader(HeaderFooterKind.Even).Paragraph("Even");

        DocumentAssert.IsValid(document);
        Assert.That(
            SettingsChildren(document),
            Is.EqualTo(["defaultTabStop", "evenAndOddHeaders", "compat", "rsids"]));
    }

    static List<string> SettingsChildren(Document document)
    {
        using var stream = new MemoryStream(document.ToArray());
        using var package = WordprocessingDocument.Open(stream, false);
        return package.MainDocumentPart!.DocumentSettingsPart!.Settings!.ChildElements
            .Select(_ => _.LocalName)
            .ToList();
    }

    static byte[] Create(CreateOverload overload)
    {
        switch (overload)
        {
            case CreateOverload.InMemory:
            {
                using var document = Document.Create();
                document.Body.Paragraph("text");
                return document.ToArray();
            }
            case CreateOverload.Stream:
            {
                var stream = new MemoryStream();
                using (var document = Document.Create(stream))
                {
                    document.Body.Paragraph("text");
                }

                return stream.ToArray();
            }
            case CreateOverload.Path:
            {
                var path = System.IO.Path.Combine(System.IO.Path.GetTempPath(), $"{Guid.NewGuid():N}.docx");
                try
                {
                    using (var document = Document.Create(path))
                    {
                        document.Body.Paragraph("text");
                    }

                    return File.ReadAllBytes(path);
                }
                finally
                {
                    File.Delete(path);
                }
            }
            default:
                throw new ArgumentOutOfRangeException(nameof(overload), overload, null);
        }
    }

    // A document produced by something other than this library, stating no styles and only the
    // settings given.
    static byte[] Template(W.Settings? settings)
    {
        var stream = new MemoryStream();
        using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();
            main.Document = new(new W.Body(new W.Paragraph(new W.Run(new W.Text("template")))));
            if (settings != null)
            {
                main.AddNewPart<DocumentSettingsPart>().Settings = settings;
            }
        }

        return stream.ToArray();
    }
}
