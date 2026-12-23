using OpenXmlKit.Streaming;

/// <summary>
/// Writes SDK elements the way the SDK's own save does, which is to leave out empty text.
/// </summary>
/// <remarks>
/// An element with empty text writes it as an empty string. That is enough for an <see cref="XmlWriter"/>
/// to write <c>&lt;t&gt;&lt;/t&gt;</c> rather than <c>&lt;t /&gt;</c>. The SDK saves through an internal
/// writer, <c>XmlDOMTextWriter</c>, that drops the empty string, so a file written here would otherwise
/// differ from the same one saved by it.
/// </remarks>
sealed class ElementWriter(Stream stream) :
    XmlWriter
{
    XmlWriter inner = Create(stream, OpenXmlPackageWriter.XmlSettings);

    public override WriteState WriteState => inner.WriteState;

    public override void WriteString(string? text)
    {
        if (!string.IsNullOrEmpty(text))
        {
            inner.WriteString(text);
        }
    }

    // Passed on even when it is empty. HeldRows closes a start tag with that.
    public override void WriteRaw(string data) =>
        inner.WriteRaw(data);

    public override void WriteRaw(char[] buffer, int index, int count) =>
        inner.WriteRaw(buffer, index, count);

    public override void WriteStartElement(string? prefix, string localName, string? ns) =>
        inner.WriteStartElement(prefix, localName, ns);

    public override void WriteEndElement() =>
        inner.WriteEndElement();

    public override void WriteFullEndElement() =>
        inner.WriteFullEndElement();

    public override void WriteStartAttribute(string? prefix, string localName, string? ns) =>
        inner.WriteStartAttribute(prefix, localName, ns);

    public override void WriteEndAttribute() =>
        inner.WriteEndAttribute();

    public override string? LookupPrefix(string ns) =>
        inner.LookupPrefix(ns);

    public override void WriteStartDocument() =>
        inner.WriteStartDocument();

    public override void WriteStartDocument(bool standalone) =>
        inner.WriteStartDocument(standalone);

    public override void WriteEndDocument() =>
        inner.WriteEndDocument();

    public override void WriteDocType(string name, string? pubid, string? sysid, string? subset) =>
        inner.WriteDocType(name, pubid, sysid, subset);

    public override void WriteCData(string? text) =>
        inner.WriteCData(text);

    public override void WriteComment(string? text) =>
        inner.WriteComment(text);

    public override void WriteProcessingInstruction(string name, string? text) =>
        inner.WriteProcessingInstruction(name, text);

    public override void WriteEntityRef(string name) =>
        inner.WriteEntityRef(name);

    public override void WriteCharEntity(char ch) =>
        inner.WriteCharEntity(ch);

    public override void WriteSurrogateCharEntity(char lowChar, char highChar) =>
        inner.WriteSurrogateCharEntity(lowChar, highChar);

    public override void WriteWhitespace(string? ws) =>
        inner.WriteWhitespace(ws);

    public override void WriteChars(char[] buffer, int index, int count) =>
        inner.WriteChars(buffer, index, count);

    public override void WriteBase64(byte[] buffer, int index, int count) =>
        inner.WriteBase64(buffer, index, count);

    public override void Flush() =>
        inner.Flush();

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            inner.Dispose();
        }
    }
}
