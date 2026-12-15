namespace OpenXmlKit.Word;

/// <summary>
/// Appends block content to a container, keeping a table separated from whatever follows it.
/// </summary>
/// <remarks>
/// Two tables with nothing between them are read as one table with all the rows, and a container
/// that ends on a table is repaired by Word, so every table is followed by an empty paragraph.
/// A paragraph appended straight after does both jobs itself, though, and leaving the empty one in
/// front of it renders as a blank line nobody asked for — a heading under a table sat a line lower
/// than it should. So the one inserted after the last table is remembered here, and taken out again
/// if a paragraph is what comes next. Only that one: an empty paragraph a caller added is content,
/// and stays.
/// <para>
/// Shared by <see cref="BlockContainer"/> and <see cref="Cell"/>, which is not one: a cell gets two
/// nested tables in a row just as the body gets two tables.
/// </para>
/// </remarks>
sealed class BlockAppender(OpenXmlElement container, Action<OpenXmlElement> insert)
{
    W.Paragraph? separator;

    public void Append(OpenXmlElement child)
    {
        if (child is W.Paragraph)
        {
            RemoveSeparator();
        }

        // Anything else appended after the separator makes it permanent: it is no longer the last
        // block, so nothing that comes later can take its place.
        separator = null;
        insert(child);
        // A paragraph or table built standalone registered its pictures and links with the main
        // part, which is the wrong one if this container is a header, footer or note.
        PartRelationships.MoveInto(child);

        if (child is W.Table)
        {
            separator = new();
            insert(separator);
        }
    }

    // Only while it is exactly as it was inserted: still in this container, still empty, and still
    // the last block (a body's own section properties come after it, and do not count). Something
    // reaching it through the escape hatch and writing into it, or appending past it, makes it
    // content.
    void RemoveSeparator()
    {
        if (separator is not { } pending ||
            !ReferenceEquals(pending.Parent, container) ||
            pending.HasChildren ||
            pending.NextSibling() is not (null or W.SectionProperties))
        {
            return;
        }

        pending.Remove();
    }
}
