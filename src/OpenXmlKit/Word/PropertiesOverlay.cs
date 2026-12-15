namespace OpenXmlKit.Word;

/// <summary>
/// Lays the children of one properties element over another that is already in the document:
/// what is stated wins, and what is not stated is left as it was.
/// </summary>
/// <remarks>
/// <see cref="Font.MergeFrom"/> does this for the model, but the model cannot hold everything an
/// existing element can — the theme font references a new document's defaults carry are the case
/// that matters — so reading the element into a model, merging and writing it back would drop
/// them. This works on the elements instead.
/// <para>
/// Most children are one value, and a stated one replaces the child of the same name. A few
/// carry several of the model's properties as attributes — <c>rFonts</c> a face per script,
/// <c>spacing</c> before, after and the line, <c>ind</c> each side — and those are merged by
/// attribute, so stating the face for Latin text does not drop the theme reference for East Asian
/// text. Stating an attribute also removes the ones Word would let override it: a face replaces
/// the theme reference for the same script, which Word otherwise honours over the name, and a
/// space in twips replaces the same space stated in lines or as automatic.
/// </para>
/// </remarks>
static class PropertiesOverlay
{
    internal static void Apply(OpenXmlCompositeElement target, OpenXmlCompositeElement stated)
    {
        foreach (var child in stated.ChildElements.ToList())
        {
            child.Remove();
            if (IsMergedByAttribute(child) &&
                target.ChildElements.FirstOrDefault(_ => _.GetType() == child.GetType()) is { } existing)
            {
                OverlayAttributes(existing, child);
                continue;
            }

            // Removes any child of the same name and puts this one at its schema position.
            SchemaOrder.Place(target, child);
        }
    }

    static bool IsMergedByAttribute(OpenXmlElement element) =>
        element is W.RunFonts or
            W.Languages or
            W.Underline or
            W.SpacingBetweenLines or
            W.Indentation;

    static void OverlayAttributes(OpenXmlElement existing, OpenXmlElement stated)
    {
        foreach (var attribute in stated.GetAttributes())
        {
            foreach (var overridden in OverriddenBy(stated, attribute.LocalName))
            {
                existing.RemoveAttribute(overridden, attribute.NamespaceUri);
            }

            existing.SetAttribute(attribute);
        }
    }

    // The attributes Word would honour over the one stated, had they been left in place.
    static string[] OverriddenBy(OpenXmlElement element, string attribute) =>
        (element, attribute) switch
        {
            (W.RunFonts, "ascii") => ["asciiTheme"],
            (W.RunFonts, "hAnsi") => ["hAnsiTheme"],
            (W.RunFonts, "eastAsia") => ["eastAsiaTheme"],
            (W.RunFonts, "cs") => ["cstheme"],
            (W.Underline, "color") => ["themeColor", "themeTint", "themeShade"],
            (W.SpacingBetweenLines, "before") => ["beforeLines", "beforeAutospacing"],
            (W.SpacingBetweenLines, "after") => ["afterLines", "afterAutospacing"],
            // left and start are the legacy and current names for one side, and Word reads either.
            (W.Indentation, "left") => ["start", "leftChars", "startChars"],
            (W.Indentation, "right") => ["end", "rightChars", "endChars"],
            // First-line and hanging are one slot pulling in opposite directions.
            (W.Indentation, "firstLine") => ["firstLineChars", "hanging", "hangingChars"],
            (W.Indentation, "hanging") => ["hangingChars", "firstLine", "firstLineChars"],
            _ => []
        };
}
