using OpenXmlKit.Word;

/// <summary>
/// Colour parsing, and the span overload the HTML-facing consumers need.
/// </summary>
public class ColorTests
{
    [Test]
    public async Task ParsesTheFormsWordAndCssBothUse()
    {
        await Assert.That(Color.Parse("#C00000")).IsEqualTo(Color.FromRgb(0xC00000));
        await Assert.That(Color.Parse("C00000")).IsEqualTo(Color.FromRgb(0xC00000));
        // #RGB is shorthand for #RRGGBB, each digit doubled.
        await Assert.That(Color.Parse("#0AF")).IsEqualTo(Color.FromRgb(0x00AAFF));
        await Assert.That(Color.Parse("auto").IsAuto).IsTrue();
        await Assert.That(Color.Parse("  #C00000  ")).IsEqualTo(Color.FromRgb(0xC00000));
    }

    [Test]
    public async Task RejectsWhatItCannotRead()
    {
        await Assert.That(Color.TryParse("", out _)).IsFalse();
        await Assert.That(Color.TryParse("#12345", out _)).IsFalse();
        await Assert.That(Color.TryParse("#GGGGGG", out _)).IsFalse();
        await Assert.That(Color.TryParse(null, out _)).IsFalse();
    }

    [Test]
    public async Task ASliceParsesWithoutBeingMaterialised()
    {
        // The shape the CSS parsers hand over: a colour is a slice of a declaration, which is a
        // slice of the style attribute it came from. None of those need to become strings.
        const string declaration = "color:#C00000;font-weight:bold";
        var value = declaration.AsSpan("color:".Length, "#C00000".Length);

        await Assert.That(Color.TryParse(value, out var color)).IsTrue();
        await Assert.That(color).IsEqualTo(Color.FromRgb(0xC00000));
    }

    [Test]
    public async Task TheTwoOverloadsAgree()
    {
        string[] values = ["#C00000", "C00000", "#0AF", "auto", "  #FFF  ", "", "#12345", "nonsense"];
        foreach (var value in values)
        {
            var fromString = Color.TryParse(value, out var stringColor);
            var fromSpan = Color.TryParse(value.AsSpan(), out var spanColor);

            await Assert.That(fromSpan).IsEqualTo(fromString).Because(value);
            await Assert.That(spanColor).IsEqualTo(stringColor).Because(value);
        }
    }

    [Test]
    public async Task AnEmptySpanIsNotAColour()
    {
        // The string overload has null to reject; the span overload has only emptiness.
        await Assert.That(Color.TryParse(default(ReadOnlySpan<char>), out var color)).IsFalse();
        await Assert.That(color.IsAuto).IsTrue();
    }

    [Test]
    public async Task ArgbHexIsExcelsEightDigitAlphaFirstForm()
    {
        await Assert.That(Color.Parse("#C00000").ToArgbHex()).IsEqualTo("FFC00000");
        await Assert.That(Color.FromRgb(0x00AAFF).ToArgbHex()).IsEqualTo("FF00AAFF");

        // Word's own six-digit form is what Value carries; the two differ only by the alpha byte
        // Excel insists on and Word has no place for.
        await Assert.That(Color.Parse("#C00000").ToString()).IsEqualTo("#C00000");
    }

    [Test]
    public async Task HexIsWhatWordWrites()
    {
        await Assert.That(Color.Parse("#C00000").ToHex()).IsEqualTo("C00000");
        await Assert.That(Color.Parse("#0AF").ToHex()).IsEqualTo("00AAFF");

        // auto is a value ST_HexColor accepts, so it comes back as itself rather than as null —
        // unlike ToArgbHex, where Excel has no way to say it.
        await Assert.That(Color.Auto.ToHex()).IsEqualTo("auto");
        await Assert.That(Color.Auto.ToArgbHex()).IsNull();
    }

    [Test]
    public async Task AColourWithNoRgbHasNoArgb()
    {
        // Assigning null to an Rgb attribute leaves it out, which is what both of these mean.
        await Assert.That(Color.Auto.ToArgbHex()).IsNull();
        await Assert.That(Color.FromTheme(ThemeColor.Accent1).ToArgbHex()).IsNull();
    }

    [Test]
    public async Task EightDigitInputIsNotParsedBecauseItsOrderIsAmbiguous()
    {
        // Excel writes AARRGGBB and CSS writes RRGGBBAA. Nothing in the string says which, so
        // reading it either way would silently swap a channel for the alpha on half the inputs.
        await Assert.That(Color.TryParse("FFC00000", out _)).IsFalse();
        await Assert.That(Color.TryParse("#FFC00000", out _)).IsFalse();
    }

    [Test]
    public async Task ArgbIsReadAlphaFirst()
    {
        await Assert.That(Color.TryParseArgb("FFC00000", out var opaque)).IsTrue();
        await Assert.That(opaque).IsEqualTo(Color.FromRgb(0xC00000));

        await Assert.That(Color.TryParseArgb("#FFEFEFEF", out var hashed)).IsTrue();
        await Assert.That(hashed).IsEqualTo(Color.FromRgb(0xEFEFEF));

        // Read for validity, then dropped: a Color has no alpha to keep, and ToArgbHex writes FF
        // back regardless.
        await Assert.That(Color.TryParseArgb("80FFFFFF", out var translucent)).IsTrue();
        await Assert.That(translucent).IsEqualTo(Color.White);
        await Assert.That(translucent.ToArgbHex()).IsEqualTo("FFFFFFFF");
    }

    [Test]
    public async Task ArgbAlsoReadsEverythingTryParseDoes()
    {
        // The single entry point for a value that may or may not carry an alpha byte, which is
        // what a consumer accepting both forms needs.
        string[] values = ["#C00000", "C00000", "#0AF", "auto", "  #FFF  "];
        foreach (var value in values)
        {
            await Assert.That(Color.TryParseArgb(value, out var argb)).IsTrue().Because(value);
            Color.TryParse(value, out var plain);
            await Assert.That(argb).IsEqualTo(plain).Because(value);
        }
    }

    [Test]
    public async Task RubbishInTheAlphaPositionIsNotIgnored()
    {
        // Slicing the first two characters off unexamined would let this parse as C00000.
        await Assert.That(Color.TryParseArgb("ZZC00000", out _)).IsFalse();
        await Assert.That(Color.TryParseArgb(null, out _)).IsFalse();
        await Assert.That(Color.TryParseArgb("FFC0000", out _)).IsFalse();
    }

    [Test]
    public async Task ArgbRoundTripsThroughToArgbHex()
    {
        var source = Color.FromRgb(0xC00000);
        await Assert.That(Color.TryParseArgb(source.ToArgbHex(), out var parsed)).IsTrue();
        await Assert.That(parsed).IsEqualTo(source);
    }

    [Test]
    public async Task ThePlainParseStillRefusesEightDigits()
    {
        // The two methods differ precisely here, which is the reason there are two.
        await Assert.That(Color.TryParse("FFC00000", out _)).IsFalse();
        await Assert.That(Color.TryParseArgb("FFC00000", out _)).IsTrue();
    }

    [Test]
    public async Task AParsedColourSurvivesTheRoundTrip()
    {
        using var document = Document.Create();
        document.Body.AddParagraph()
            .AddRun("text").Font.Color = Color.Parse("#C00000");

        var bytes = DocumentAssert.IsValid(document);

        using var read = DocumentView.Open(bytes);
        await Assert.That(read.Body.Paragraphs.Single().Runs.Single().Font.Color).IsEqualTo(Color.FromRgb(0xC00000));
    }
}
