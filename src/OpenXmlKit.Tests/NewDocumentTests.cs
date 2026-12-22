using OpenXmlKit.Word;

/// <summary>
/// What a new document states about itself rather than leaving to whoever opens it.
/// </summary>
/// <remarks>
/// A styles part without <c>w:docDefaults</c> is laid out with whatever each viewer substitutes,
/// and a document without a settings part opens in Word 2007 compatibility mode. The values pinned
/// here are the ones Word 16 reported over COM for a document that states nothing — Calibri 12pt,
/// 8pt after, a 13.9pt multiple line — and for one that states these, which Word lays out the same.
/// </remarks>
public class NewDocumentTests
{
    public enum CreateOverload
    {
        InMemory,
        Stream,
        Path
    }

    [Test]
    [Arguments(CreateOverload.InMemory)]
    [Arguments(CreateOverload.Stream)]
    [Arguments(CreateOverload.Path)]
    public async Task EveryCreateOverloadStatesWordsDefaults(CreateOverload overload)
    {
        var bytes = Create(overload);
        DocumentAssert.IsValid(bytes);

        using var read = DocumentView.Open(bytes);
        var font = read.Styles.DefaultFont!;
        await Assert.That(font.Name).IsEqualTo("Calibri");
        await Assert.That(font.Size).IsEqualTo(Length.FromPoints(12));
        await Assert.That(font.SizeComplexScript).IsEqualTo(Length.FromPoints(12));

        var paragraph = read.Styles.DefaultParagraphFormat!;
        await Assert.That(paragraph.SpaceAfter).IsEqualTo(Length.FromPoints(8));
        await Assert.That(paragraph.LineSpacingRule).IsEqualTo(LineSpacingRule.Multiple);
        // Not 1.15: Word's line is 278/240, which is the 13.9pt it reports at 12pt.
        await Assert.That(paragraph.LineSpacingMultiple).IsEqualTo(278d / 240);
    }

    [Test]
    [Arguments(CreateOverload.InMemory)]
    [Arguments(CreateOverload.Stream)]
    [Arguments(CreateOverload.Path)]
    public async Task EveryCreateOverloadOpensInWord2013Mode(CreateOverload overload)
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
        await Assert.That(setting.Name!.Value).IsEqualTo(W.CompatSettingNameValues.CompatibilityMode);
        await Assert.That(setting.Uri!.Value).IsEqualTo("http://schemas.microsoft.com/office/word");
        await Assert.That(setting.Val!.Value).IsEqualTo("15");
    }

    [Test]
    public async Task EastAsianAndComplexScriptTextKeepsTheThemeFonts()
    {
        using var document = Document.Create();
        var styles = DocumentAssert.PartXml(document, "styles")!;

        // Word's fallback for those scripts is the theme's body fonts, not Calibri. Naming a face
        // would be a change: anything other than the theme reference moves Arabic, Hebrew and CJK
        // text to Times New Roman in Word.
        await Assert.That(styles).Contains("w:eastAsiaTheme=\"minorEastAsia\"");
        await Assert.That(styles).Contains("w:cstheme=\"minorBidi\"");
    }

    [Test]
    public async Task ContentInANewDocumentResolvesToTheDefaults()
    {
        using var document = Document.Create();
        document.Body.Paragraph("text");

        using var read = DocumentAssert.Read(document);
        var paragraph = read.Body.Paragraphs.Single();

        var font = read.Formatting.FontFor(paragraph.Runs.Single(), paragraph);
        await Assert.That(font.Name).IsEqualTo("Calibri");
        await Assert.That(font.Size).IsEqualTo(Length.FromPoints(12));

        var format = read.Formatting.FormatFor(paragraph);
        await Assert.That(format.SpaceAfter).IsEqualTo(Length.FromPoints(8));
    }

    [Test]
    public async Task SetDefaultsWithOnlyASizeKeepsTheFace()
    {
        using var document = Document.Create();
        document.Styles.SetDefaults(_ => _.Size = 11);

        var bytes = DocumentAssert.IsValid(document);
        using var read = DocumentView.Open(bytes);

        // Replacing the half instead dropped the rFonts, and Word laid the document out in Times
        // New Roman while other viewers picked a sans face of their own.
        var font = read.Styles.DefaultFont!;
        await Assert.That(font.Size).IsEqualTo(Length.FromPoints(11));
        await Assert.That(font.NameAscii).IsEqualTo("Calibri");
        await Assert.That(font.NameHighAnsi).IsEqualTo("Calibri");
        var fonts = DocDefaults(bytes).RunPropertiesDefault!.RunPropertiesBaseStyle!.RunFonts!;
        await Assert.That(fonts.EastAsiaTheme!.Value).IsEqualTo(W.ThemeFontValues.MinorEastAsia);
        await Assert.That(fonts.ComplexScriptTheme!.Value).IsEqualTo(W.ThemeFontValues.MinorBidi);

        // The paragraph half was not given, so it is untouched.
        var paragraph = read.Styles.DefaultParagraphFormat!;
        await Assert.That(paragraph.SpaceAfter).IsEqualTo(Length.FromPoints(8));
        await Assert.That(paragraph.LineSpacingMultiple).IsEqualTo(278d / 240);
    }

    [Test]
    public async Task SetDefaultsWithOnlyAFaceKeepsTheSize()
    {
        using var document = Document.Create();
        document.Styles.SetDefaults(_ => _.Name = "Arial");

        var bytes = DocumentAssert.IsValid(document);
        using var read = DocumentView.Open(bytes);

        // A font default with a face and no size is 10pt in Word.
        var font = read.Styles.DefaultFont!;
        await Assert.That(font.NameAscii).IsEqualTo("Arial");
        await Assert.That(font.NameHighAnsi).IsEqualTo("Arial");
        await Assert.That(font.Size).IsEqualTo(Length.FromPoints(12));
        await Assert.That(font.SizeComplexScript).IsEqualTo(Length.FromPoints(12));

        // Naming a face is about Latin text. East Asian and complex-script text stay on the theme
        // fonts, because naming nothing for them in Word moves them to Times New Roman.
        var fonts = DocDefaults(bytes).RunPropertiesDefault!.RunPropertiesBaseStyle!.RunFonts!;
        await Assert.That(fonts.EastAsia).IsNull();
        await Assert.That(fonts.EastAsiaTheme!.Value).IsEqualTo(W.ThemeFontValues.MinorEastAsia);
        await Assert.That(fonts.ComplexScript).IsNull();
        await Assert.That(fonts.ComplexScriptTheme!.Value).IsEqualTo(W.ThemeFontValues.MinorBidi);
    }

    [Test]
    public async Task SetDefaultsNamingEveryScriptReplacesTheThemeReferences()
    {
        using var document = Document.Create();
        document.Styles.SetDefaults(
            _ =>
            {
                _.Name = "Arial";
                _.NameEastAsia = "MS Mincho";
                _.NameComplexScript = "Arial";
            });

        var bytes = DocumentAssert.IsValid(document);

        // Word honours a theme reference over a name for the same script, so leaving the reference
        // in place would make the name do nothing.
        var fonts = DocDefaults(bytes).RunPropertiesDefault!.RunPropertiesBaseStyle!.RunFonts!;
        await Assert.That(fonts.EastAsia!.Value).IsEqualTo("MS Mincho");
        await Assert.That(fonts.EastAsiaTheme).IsNull();
        await Assert.That(fonts.ComplexScript!.Value).IsEqualTo("Arial");
        await Assert.That(fonts.ComplexScriptTheme).IsNull();
    }

    [Test]
    public async Task SetDefaultsWithOnlyTheSpaceAfterKeepsTheLine()
    {
        using var document = Document.Create();
        document.Styles.SetDefaults(paragraph: _ => _.SpaceAfter = 0);

        var bytes = DocumentAssert.IsValid(document);
        using var read = DocumentView.Open(bytes);

        // A paragraph default that states only the space after is single-spaced in Word.
        var paragraph = read.Styles.DefaultParagraphFormat!;
        await Assert.That(paragraph.SpaceAfter).IsEqualTo(Length.Zero);
        await Assert.That(paragraph.LineSpacingRule).IsEqualTo(LineSpacingRule.Multiple);
        await Assert.That(paragraph.LineSpacingMultiple).IsEqualTo(278d / 240);

        // The font half was not given, so it is untouched.
        var font = read.Styles.DefaultFont!;
        await Assert.That(font.Name).IsEqualTo("Calibri");
        await Assert.That(font.Size).IsEqualTo(Length.FromPoints(12));
    }

    [Test]
    public async Task SetDefaultsCanStillAskForSingleSpacing()
    {
        using var document = Document.Create();
        document.Styles.SetDefaults(
            paragraph: _ =>
            {
                _.SpaceAfter = 0;
                _.LineSpacingMultiple = 1;
            });

        using var read = DocumentView.Open(DocumentAssert.IsValid(document));
        var paragraph = read.Styles.DefaultParagraphFormat!;
        await Assert.That(paragraph.SpaceAfter).IsEqualTo(Length.Zero);
        await Assert.That(paragraph.LineSpacingRule).IsEqualTo(LineSpacingRule.Multiple);
        await Assert.That(paragraph.LineSpacingMultiple).IsEqualTo(1);
    }

    [Test]
    public async Task SetDefaultsPutsWhatItAddsWhereTheSchemaSays()
    {
        using var document = Document.Create();
        // Bold and colour go between the rFonts and the sz already there, and lang after them.
        document.Styles.SetDefaults(
            _ =>
            {
                _.Language = "en-AU";
                _.Color = Color.Parse("FF0000");
                _.Bold = Toggle.On;
            });

        var bytes = DocumentAssert.IsValid(document);
        var children = DocDefaults(bytes).RunPropertiesDefault!.RunPropertiesBaseStyle!.ChildElements
            .Select(_ => _.LocalName);
        await Assert.That(children).IsEquivalentTo(["rFonts", "b", "color", "sz", "szCs", "lang"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task SetDefaultsMergesOntoATemplatesOwnDefaults()
    {
        // What Word 2016 writes into a blank document: faces through the theme, 11pt, and spacing
        // that also states the space after as automatic. A hanging indent is added so the
        // first-line indent below has something to displace.
        var docDefaults = new W.DocDefaults
        {
            RunPropertiesDefault = new()
            {
                RunPropertiesBaseStyle = new()
                {
                    RunFonts = new()
                    {
                        AsciiTheme = W.ThemeFontValues.MinorHighAnsi,
                        HighAnsiTheme = W.ThemeFontValues.MinorHighAnsi,
                        EastAsiaTheme = W.ThemeFontValues.MinorHighAnsi,
                        ComplexScriptTheme = W.ThemeFontValues.MinorBidi
                    },
                    FontSize = new()
                    {
                        Val = "22"
                    }
                }
            },
            ParagraphPropertiesDefault = new()
            {
                ParagraphPropertiesBaseStyle = new()
                {
                    SpacingBetweenLines = new()
                    {
                        After = "160",
                        AfterAutoSpacing = true,
                        Line = "259",
                        LineRule = W.LineSpacingRuleValues.Auto
                    },
                    Indentation = new()
                    {
                        Hanging = "360"
                    }
                }
            }
        };

        using var document = Document.OpenForAppend(Template(null, docDefaults));
        document.Styles.SetDefaults(
            font => font.Name = "Arial",
            paragraph =>
            {
                paragraph.SpaceAfter = 0;
                paragraph.FirstLineIndent = Length.FromPoints(36);
            });

        var bytes = DocumentAssert.IsValid(document);
        var defaults = DocDefaults(bytes);

        // The face is stated for Latin text, so the theme references for it go: Word would honour
        // them over the name. The template's own references for the other scripts stay.
        var fonts = defaults.RunPropertiesDefault!.RunPropertiesBaseStyle!.RunFonts!;
        await Assert.That(fonts.Ascii!.Value).IsEqualTo("Arial");
        await Assert.That(fonts.HighAnsi!.Value).IsEqualTo("Arial");
        await Assert.That(fonts.AsciiTheme).IsNull();
        await Assert.That(fonts.HighAnsiTheme).IsNull();
        await Assert.That(fonts.EastAsiaTheme!.Value).IsEqualTo(W.ThemeFontValues.MinorHighAnsi);
        await Assert.That(fonts.ComplexScriptTheme!.Value).IsEqualTo(W.ThemeFontValues.MinorBidi);
        await Assert.That(defaults.RunPropertiesDefault.RunPropertiesBaseStyle.FontSize!.Val!.Value).IsEqualTo("22");

        // Automatic spacing would win over the zero, so stating the space after removes it.
        var spacing = defaults.ParagraphPropertiesDefault!.ParagraphPropertiesBaseStyle!.SpacingBetweenLines!;
        await Assert.That(spacing.After!.Value).IsEqualTo("0");
        await Assert.That(spacing.AfterAutoSpacing).IsNull();
        await Assert.That(spacing.Line!.Value).IsEqualTo("259");
        await Assert.That(spacing.LineRule!.Value).IsEqualTo(W.LineSpacingRuleValues.Auto);

        // First-line and hanging are one slot, so stating one removes the other.
        var indentation = defaults.ParagraphPropertiesDefault.ParagraphPropertiesBaseStyle.Indentation!;
        await Assert.That(indentation.FirstLine!.Value).IsEqualTo("720");
        await Assert.That(indentation.Hanging).IsNull();
    }

    [Test]
    public async Task SetDefaultsDoesNotDuplicateTheDefaultsElement()
    {
        using var document = Document.Create();
        document.Styles.SetDefaults(_ => _.Size = 10, _ => _.SpaceAfter = 0);
        document.Styles.EnsureBuiltIn(BuiltInStyle.Heading1);

        var styles = DocumentAssert.PartXml(document, "styles")!;
        await Assert.That(Regex.Matches(styles, "<w:docDefaults>").Count).IsEqualTo(1);
        // docDefaults leads the part, ahead of every style definition.
        await Assert.That(
            styles.IndexOf("<w:docDefaults>", StringComparison.Ordinal))
            .IsLessThan(styles.IndexOf("<w:style ", StringComparison.Ordinal));
        DocumentAssert.IsValid(document);
    }

    [Test]
    public async Task OpenForAppendLeavesTheDocumentsOwnDefaultsAndSettingsAlone()
    {
        // A template that states neither: what it says, or does not, is what the appended content
        // is meant to inherit, so appending to it must not write a new document's values in.
        using var document = Document.OpenForAppend(Template(null));
        document.Body.Paragraph("appended");

        using var stream = new MemoryStream(document.ToArray());
        using var package = WordprocessingDocument.Open(stream, false);
        var main = package.MainDocumentPart!;
        await Assert.That(main.StyleDefinitionsPart).IsNull();
        await Assert.That(main.DocumentSettingsPart).IsNull();
    }

    [Test]
    public async Task EvenPageHeadersGoAheadOfCompat()
    {
        using var document = Document.Create();
        document.Body.Section.AddHeader(HeaderFooterKind.Even).Paragraph("Even");
        document.Body.Paragraph("Body.");

        DocumentAssert.IsValid(document);

        // evenAndOddHeaders precedes compat in CT_Settings. Appended, it landed after the compat a
        // new document now carries, and the settings part was out of sequence.
        await Assert.That(SettingsChildren(document)).IsEquivalentTo(["evenAndOddHeaders", "compat"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task EvenPageHeadersInAnOpenedDocumentGoWhereTheSchemaSays()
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
        await Assert.That(
            SettingsChildren(document))
            .IsEquivalentTo(["defaultTabStop", "evenAndOddHeaders", "compat", "rsids"], CollectionOrdering.Matching);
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
                using var directory = new TempDirectory();
                var path = directory.BuildPath("document.docx");
                using (var document = Document.Create(path))
                {
                    document.Body.Paragraph("text");
                }

                return File.ReadAllBytes(path);
            }
            default:
                throw new ArgumentOutOfRangeException(nameof(overload), overload, null);
        }
    }

    static W.DocDefaults DocDefaults(byte[] bytes)
    {
        using var stream = new MemoryStream(bytes);
        using var package = WordprocessingDocument.Open(stream, false);
        var styles = package.MainDocumentPart!.StyleDefinitionsPart!.Styles!;
        return (W.DocDefaults) styles.GetFirstChild<W.DocDefaults>()!.CloneNode(true);
    }

    // A document produced by something other than this library, stating only the settings and
    // document defaults given.
    static byte[] Template(W.Settings? settings, W.DocDefaults? docDefaults = null)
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

            if (docDefaults != null)
            {
                main.AddNewPart<StyleDefinitionsPart>().Styles = new(docDefaults);
            }
        }

        return stream.ToArray();
    }
}
