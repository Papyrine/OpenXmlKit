namespace OpenXmlKit.Streaming;

/// <summary>
/// The relationships of one part, or of the package. An id is used once: a package that repeats one
/// opens in nothing.
/// </summary>
class RelationshipList
{
    HashSet<string> ids = new(StringComparer.Ordinal);
    int lastId;

    public List<PartRelationship> Items { get; } = [];

    /// <summary>
    /// Adds a relationship, and returns its id. Without <paramref name="id"/> it gets the next
    /// <c>rId{n}</c> that nothing has.
    /// </summary>
    public string Add(Uri targetUri, string relationshipType, TargetMode targetMode, string? id)
    {
        if (id is null)
        {
            do
            {
                id = "rId" + (++lastId).ToString(CultureInfo.InvariantCulture);
            } while (!ids.Add(id));
        }
        else if (!ids.Add(id))
        {
            throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, "A relationship with the id '{0}' has already been added.", id), nameof(id));
        }

        Items.Add(new(targetUri, relationshipType, id, targetMode));
        return id;
    }
}
