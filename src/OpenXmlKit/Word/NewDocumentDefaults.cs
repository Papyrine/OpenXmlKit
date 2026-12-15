namespace OpenXmlKit.Word;

/// <summary>
/// What <see cref="Document.Create()"/> writes into a new document so that it does not depend on
/// whoever opens it.
/// </summary>
/// <remarks>
/// A styles part without <c>w:docDefaults</c> leaves every viewer to substitute its own, and they
/// disagree. Word, measured over COM, lays such a document out in Calibri 12pt with 8pt after each
/// paragraph and a 278/240 multiple line (13.9pt at 12pt); other renderers pick other values. These
/// are Word's values written out, so a document looks in Word exactly as it did before they were
/// stated, and every other viewer now agrees with it. The heading definitions in
/// <see cref="BuiltInStyleDefinitions"/> are Word's own and assume them.
/// <para>
/// Word substitutes per half: a styles part with <c>rPrDefault</c> but no <c>pPrDefault</c> still
/// gets Word's paragraph values, and the reverse, but a half that is present is read as stated —
/// an <c>rPrDefault</c> with no <c>sz</c> is 10pt, and one with no face is Times New Roman.
/// <see cref="Styles.SetDefaults"/> therefore merges what it is given onto these values rather
/// than replacing the half, so a caller who sets only the size keeps the face, and the reverse.
/// </para>
/// <para>
/// East Asian and complex-script text is not given a face: Word's fallback for those is the theme's
/// body fonts, so they are written as theme references rather than as a name that would move
/// Arabic, Hebrew and CJK text to Times New Roman.
/// </para>
/// </remarks>
static class NewDocumentDefaults
{
    internal static W.DocDefaults DocDefaults() =>
        new()
        {
            RunPropertiesDefault = new()
            {
                RunPropertiesBaseStyle = new()
                {
                    RunFonts = new()
                    {
                        Ascii = "Calibri",
                        HighAnsi = "Calibri",
                        EastAsiaTheme = W.ThemeFontValues.MinorEastAsia,
                        ComplexScriptTheme = W.ThemeFontValues.MinorBidi
                    },
                    // Half-points.
                    FontSize = new()
                    {
                        Val = "24"
                    },
                    FontSizeComplexScript = new()
                    {
                        Val = "24"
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
                        // Under the auto rule, 240ths of a line.
                        Line = "278",
                        LineRule = W.LineSpacingRuleValues.Auto
                    }
                }
            }
        };

    /// <summary>
    /// A settings part stating the Word 2013+ layout. Without one, Word opens the document in
    /// compatibility mode 12 — Word 2007 — with the newer layout and features switched off.
    /// </summary>
    internal static W.Settings Settings()
    {
        var settings = new W.Settings();
        // compat is past the point where the SDK stops generating typed properties for CT_Settings.
        SchemaOrder.Place(
            settings,
            new W.Compatibility(
                new W.CompatibilitySetting
                {
                    Name = W.CompatSettingNameValues.CompatibilityMode,
                    Uri = "http://schemas.microsoft.com/office/word",
                    Val = "15"
                }));
        return settings;
    }
}
