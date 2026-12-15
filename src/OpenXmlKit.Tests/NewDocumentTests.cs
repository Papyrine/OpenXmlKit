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
    public void SetDefaultsWithOnlyASizeKeepsTheFace()
    {
        using var document = Document.Create();
        document.Styles.SetDefaults(_ => _.Size = 11);

        var bytes = DocumentAssert.IsValid(document);
        using var read = DocumentView.Open(bytes);

        // Replacing the half instead dropped the rFonts, and Word laid the document out in Times
        // New Roman while other viewers picked a sans face of their own.
        var font = read.Styles.DefaultFont!;
        Assert.That(font.Size, Is.EqualTo(Length.FromPoints(11)));
        Assert.That(font.NameAscii, Is.EqualTo("Calibri"));
        Assert.That(font.NameHighAnsi, Is.EqualTo("Calibri"));
        var fonts = DocDefaults(bytes).RunPropertiesDefault!.RunPropertiesBaseStyle!.RunFonts!;
        Assert.That(fonts.EastAsiaTheme!.Value, Is.EqualTo(W.ThemeFontValues.MinorEastAsia));
        Assert.That(fonts.ComplexScriptTheme!.Value, Is.EqualTo(W.ThemeFontValues.MinorBidi));

        // The paragraph half was not given, so it is untouched.
        var paragraph = read.Styles.DefaultParagraphFormat!;
        Assert.That(paragraph.SpaceAfter, Is.EqualTo(Length.FromPoints(8)));
        Assert.That(paragraph.LineSpacingMultiple, Is.EqualTo(278d / 240));
    }

    [Test]
    public void SetDefaultsWithOnlyAFaceKeepsTheSize()
    {
        using var document = Document.Create();
        document.Styles.SetDefaults(_ => _.Name = "Arial");

        var bytes = DocumentAssert.IsValid(document);
        using var read = DocumentView.Open(bytes);

        // A font default with a face and no size is 10pt in Word.
        var font = read.Styles.DefaultFont!;
        Assert.That(font.NameAscii, Is.EqualTo("Arial"));
        Assert.That(font.NameHighAnsi, Is.EqualTo("Arial"));
        Assert.That(font.Size, Is.EqualTo(Length.FromPoints(12)));
        Assert.That(font.SizeComplexScript, Is.EqualTo(Length.FromPoints(12)));

        // Naming a face is about Latin text. East Asian and complex-script text stay on the theme
        // fonts, because naming nothing for them in Word moves them to Times New Roman.
        var fonts = DocDefaults(bytes).RunPropertiesDefault!.RunPropertiesBaseStyle!.RunFonts!;
        Assert.That(fonts.EastAsia, Is.Null);
        Assert.That(fonts.EastAsiaTheme!.Value, Is.EqualTo(W.ThemeFontValues.MinorEastAsia));
        Assert.That(fonts.ComplexScript, Is.Null);
        Assert.That(fonts.ComplexScriptTheme!.Value, Is.EqualTo(W.ThemeFontValues.MinorBidi));
    }

    [Test]
    public void SetDefaultsNamingEveryScriptReplacesTheThemeReferences()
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
        Assert.That(fonts.EastAsia!.Value, Is.EqualTo("MS Mincho"));
        Assert.That(fonts.EastAsiaTheme, Is.Null);
        Assert.That(fonts.ComplexScript!.Value, Is.EqualTo("Arial"));
        Assert.That(fonts.ComplexScriptTheme, Is.Null);
    }

    [Test]
    public void SetDefaultsWithOnlyTheSpaceAfterKeepsTheLine()
    {
        using var document = Document.Create();
        document.Styles.SetDefaults(paragraph: _ => _.SpaceAfter = 0);

        var bytes = DocumentAssert.IsValid(document);
        using var read = DocumentView.Open(bytes);

        // A paragraph default that states only the space after is single-spaced in Word.
        var paragraph = read.Styles.DefaultParagraphFormat!;
        Assert.That(paragraph.SpaceAfter, Is.EqualTo(Length.Zero));
        Assert.That(paragraph.LineSpacingRule, Is.EqualTo(LineSpacingRule.Multiple));
        Assert.That(paragraph.LineSpacingMultiple, Is.EqualTo(278d / 240));

        // The font half was not given, so it is untouched.
        var font = read.Styles.DefaultFont!;
        Assert.That(font.Name, Is.EqualTo("Calibri"));
        Assert.That(font.Size, Is.EqualTo(Length.FromPoints(12)));
    }

    [Test]
    public void SetDefaultsCanStillAskForSingleSpacing()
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
        Assert.That(paragraph.SpaceAfter, Is.EqualTo(Length.Zero));
        Assert.That(paragraph.LineSpacingRule, Is.EqualTo(LineSpacingRule.Multiple));
        Assert.That(paragraph.LineSpacingMultiple, Is.EqualTo(1));
    }

    [Test]
    public void SetDefaultsPutsWhatItAddsWhereTheSchemaSays()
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
        Assert.That(children, Is.EqualTo(["rFonts", "b", "color", "sz", "szCs", "lang"]));
    }

    [Test]
    public void SetDefaultsMergesOntoATemplatesOwnDefaults()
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
        Assert.That(fonts.Ascii!.Value, Is.EqualTo("Arial"));
        Assert.That(fonts.HighAnsi!.Value, Is.EqualTo("Arial"));
        Assert.That(fonts.AsciiTheme, Is.Null);
        Assert.That(fonts.HighAnsiTheme, Is.Null);
        Assert.That(fonts.EastAsiaTheme!.Value, Is.EqualTo(W.ThemeFontValues.MinorHighAnsi));
        Assert.That(fonts.ComplexScriptTheme!.Value, Is.EqualTo(W.ThemeFontValues.MinorBidi));
        Assert.That(defaults.RunPropertiesDefault.RunPropertiesBaseStyle.FontSize!.Val!.Value, Is.EqualTo("22"));

        // Automatic spacing would win over the zero, so stating the space after removes it.
        var spacing = defaults.ParagraphPropertiesDefault!.ParagraphPropertiesBaseStyle!.SpacingBetweenLines!;
        Assert.That(spacing.After!.Value, Is.EqualTo("0"));
        Assert.That(spacing.AfterAutoSpacing, Is.Null);
        Assert.That(spacing.Line!.Value, Is.EqualTo("259"));
        Assert.That(spacing.LineRule!.Value, Is.EqualTo(W.LineSpacingRuleValues.Auto));

        // First-line and hanging are one slot, so stating one removes the other.
        var indentation = defaults.ParagraphPropertiesDefault.ParagraphPropertiesBaseStyle.Indentation!;
        Assert.That(indentation.FirstLine!.Value, Is.EqualTo("720"));
        Assert.That(indentation.Hanging, Is.Null);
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
