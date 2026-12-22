using OpenXmlKit.Word;

/// <summary>
/// The characters XML forbids, which nothing rejects until Save.
/// </summary>
public class XmlCharsTests
{
    [Test]
    public async Task CleanTextIsReturnedUntouched()
    {
        const string value = "Ordinary text\twith a tab\nand a newline.";
        await Assert.That(XmlChars.Strip(value)).IsSameReferenceAs(value);
        await Assert.That(XmlChars.IsValid(value)).IsTrue();
    }

    [Test]
    public async Task ForbiddenControlsAreRemoved()
    {
        await Assert.That(XmlChars.Strip("a\u0001b\u001Fc")).IsEqualTo("abc");
        // Tab, line feed and carriage return are the three controls XML keeps.
        await Assert.That(XmlChars.Strip("a\tb\nc\rd")).IsEqualTo("a\tb\nc\rd");
    }

    [Test]
    public async Task APairedSurrogateSurvivesAndALoneOneDoesNot()
    {
        // A matched pair is one character and has to be stepped over together; testing either half
        // alone would drop a perfectly valid emoji.
        await Assert.That(XmlChars.Strip("a\U0001F600b")).IsEqualTo("a\U0001F600b");
        await Assert.That(XmlChars.Strip("a\uD83Db")).IsEqualTo("ab");
        await Assert.That(XmlChars.Strip("a\uDE00b")).IsEqualTo("ab");
    }

    [Test]
    public async Task NonCharactersAreRemoved()
    {
        await Assert.That(XmlChars.Strip("a\uFFFE\uFFFFb")).IsEqualTo("ab");
        await Assert.That(XmlChars.Strip("a\uFFFDb")).IsEqualTo("a\uFFFDb");
    }

    [Test]
    public async Task CleanSpansComeBackAsTheSameMemory()
    {
        // The contract the span overload exists for: a parser holding a slice of its input pays
        // nothing for text that needs no changing.
        await Assert.That(ReturnsTheSameMemory("Ordinary text")).IsTrue();

        var dirty = "a\u0001b";
        await Assert.That(ReturnsTheSameMemory(dirty)).IsFalse();
        await Assert.That(XmlChars.Strip(dirty.AsSpan()).ToString()).IsEqualTo("ab");
    }

    [Test]
    public async Task ASurrogatePairDoesNotForceACopy() =>
        // The scan cannot tell a paired surrogate from a lone one, so it stops on both; only the
        // walk can, and having decided nothing is wrong it must hand back the original memory.
        await Assert.That(ReturnsTheSameMemory("a\U0001F600b")).IsTrue();

    // Compared here rather than in the tests, because a span cannot be held across an await.
    static bool ReturnsTheSameMemory(string value)
    {
        var source = value.AsSpan();
        return XmlChars.Strip(source) == source;
    }

    [Test]
    public async Task TheTwoOverloadsAgree()
    {
        string[] values = ["", "plain", "a\u0001b", "a\uD83Db", "a\U0001F600b", "\uFFFE", "\t\n\r"];
        foreach (var value in values)
        {
            await Assert.That(XmlChars.Strip(value.AsSpan()).ToString()).IsEqualTo(XmlChars.Strip(value)).Because(value);
        }
    }

    [Test]
    public async Task TextWrittenThroughTheBuildApiIsStripped()
    {
        using var document = Document.Create();
        document.Body.Paragraph("before\u0001after");
        document.Body.AddParagraph().AddField("PAGE", "12\u0002");

        // Without stripping this throws at save, from somewhere that cannot say which string was
        // at fault.
        var bytes = DocumentAssert.IsValid(document);

        using var read = DocumentView.Open(bytes);
        await Assert.That(read.Body.Paragraphs.First().Text).IsEqualTo("beforeafter");
        await Assert.That(read.Body.Paragraphs.ElementAt(1).Fields.Single().Value).IsEqualTo("12");
    }
}
