namespace OpenXmlKit.Word;

/// <summary>
/// The style definitions a document carries.
/// </summary>
public class Styles :
    IEnumerable<Style>
{
    readonly Document document;
    readonly Dictionary<string, Style> cache = [];

    internal Styles(Document document) =>
        this.document = document;

    W.Styles Root
    {
        get
        {
            var part = document.MainPart.StyleDefinitionsPart ??
                       document.MainPart.AddNewPart<StyleDefinitionsPart>(RelationshipId);
            return part.Styles ??= new();
        }
    }

    internal const string RelationshipId = "rStyles";

    /// <summary>
    /// The style with this id, or null.
    /// </summary>
    public Style? this[string id] => Find(id);

    /// <summary>
    /// The definition of a built-in style, if the document carries one.
    /// </summary>
    public Style? this[BuiltInStyle style] => Find(BuiltInStyleDefinitions.IdOf(style));

    /// <summary>
    /// The style with the given id, or null when the document has none.
    /// </summary>
    public Style? Find(string id)
    {
        if (cache.TryGetValue(id, out var cached))
        {
            return cached;
        }

        var element = Root
            .Elements<W.Style>()
            .FirstOrDefault(_ => _.StyleId?.Value == id);
        if (element == null)
        {
            return null;
        }

        var style = new Style(element);
        cache[id] = style;
        return style;
    }

    /// <summary>
    /// Whether the document defines a style with the given id.
    /// </summary>
    public bool Contains(string id) =>
        Find(id) != null;

    /// <summary>
    /// Whether the document already carries a definition for the built-in style.
    /// </summary>
    public bool Contains(BuiltInStyle style) =>
        Contains(BuiltInStyleDefinitions.IdOf(style));

    /// <summary>
    /// Adds a style, or returns the one already there under this id.
    /// </summary>
    public Style Add(StyleKind kind, string id, string? name = null)
    {
        if (Find(id) is { } existing)
        {
            return existing;
        }

        var style = new Style(kind, id, name);
        Root.AppendChild(style.Element);
        cache[id] = style;
        return style;
    }

    /// <summary>
    /// Adds a style and configures it.
    /// </summary>
    public Style Add(StyleKind kind, string id, string? name, Action<Style> configure)
    {
        var style = Add(kind, id, name);
        configure(style);
        return style;
    }

    /// <summary>
    /// Writes Word's own definition of a built-in style into the document, unless it already has
    /// one.
    /// </summary>
    /// <remarks>
    /// Existing definitions are left untouched, so a template's customisations survive. Styles a
    /// definition depends on come with it — <see cref="BuiltInStyle.TableGrid"/> brings
    /// <see cref="BuiltInStyle.TableNormal"/>, which is where its cell padding comes from, and the
    /// heading styles bring <see cref="BuiltInStyle.Normal"/>.
    /// </remarks>
    public Style EnsureBuiltIn(BuiltInStyle style)
    {
        foreach (var dependency in BuiltInStyleDefinitions.DependenciesOf(style))
        {
            EnsureOne(dependency);
        }

        return EnsureOne(style);
    }

    /// <summary>
    /// Writes Word's own definitions of several built-in styles.
    /// </summary>
    public Styles EnsureBuiltIn(params BuiltInStyle[] styles)
    {
        foreach (var style in styles)
        {
            EnsureBuiltIn(style);
        }

        return this;
    }

    Style EnsureOne(BuiltInStyle style)
    {
        var id = BuiltInStyleDefinitions.IdOf(style);
        if (Find(id) is { } existing)
        {
            return existing;
        }

        var element = BuiltInStyleDefinitions.Build(style);
        Root.AppendChild(element);
        var wrapper = new Style(element);
        cache[id] = wrapper;
        return wrapper;
    }

    /// <summary>
    /// The document defaults — the formatting everything inherits before any style applies.
    /// </summary>
    /// <remarks>
    /// What the callbacks state is merged onto the defaults already there, and everything they
    /// leave unstated is kept. A new document starts with Word's own values — Calibri 12pt, 8pt
    /// after, a 1.16 multiple line — so setting only the size keeps Calibri, setting only the face
    /// keeps 12pt, and setting only the space after keeps the 1.16 line. A document opened for
    /// append keeps its template's defaults the same way.
    /// <para>
    /// Merged rather than replaced because Word substitutes for a missing value per half, not per
    /// property: a font default that states a size and no face is Times New Roman in Word, while
    /// other viewers pick their own sans face, and the document is back to depending on whoever
    /// opens it. Naming a face sets it for Latin text and leaves East Asian and complex-script text
    /// on the theme fonts, unless the callback names those too. To take a value back to Word's
    /// built-in behaviour, state it: <c>LineSpacingMultiple = 1</c> for single spacing.
    /// </para>
    /// </remarks>
    public void SetDefaults(Action<Font>? font = null, Action<ParagraphFormat>? paragraph = null)
    {
        var defaults = Root.GetFirstChild<W.DocDefaults>();
        if (defaults == null)
        {
            defaults = new();
            // docDefaults leads the styles part, ahead of every style definition.
            Root.PrependChild(defaults);
        }

        if (font != null)
        {
            var model = new Font();
            font(model);
            var runDefault = defaults.RunPropertiesDefault ??= new();
            var runProperties = runDefault.RunPropertiesBaseStyle ??= new();
            if (model.ToProperties() is { } stated)
            {
                PropertiesOverlay.Apply(runProperties, stated);
            }
        }

        if (paragraph == null)
        {
            return;
        }

        var paragraphModel = new ParagraphFormat();
        paragraph(paragraphModel);
        var paragraphDefault = defaults.ParagraphPropertiesDefault ??= new();
        var paragraphProperties = paragraphDefault.ParagraphPropertiesBaseStyle ??= new();
        if (paragraphModel.ToProperties() is { } paragraphStated)
        {
            PropertiesOverlay.Apply(paragraphProperties, paragraphStated);
        }
    }

    /// <summary>
    /// Every style the document defines.
    /// </summary>
    public IEnumerator<Style> GetEnumerator()
    {
        foreach (var element in Root.Elements<W.Style>())
        {
            var id = element.StyleId?.Value ?? "";
            if (cache.TryGetValue(id, out var cached))
            {
                yield return cached;
                continue;
            }

            var style = new Style(element);
            cache[id] = style;
            yield return style;
        }
    }

    IEnumerator IEnumerable.GetEnumerator() =>
        GetEnumerator();

    internal void Save()
    {
        foreach (var style in cache.Values)
        {
            style.Flush();
        }

        document.MainPart.StyleDefinitionsPart?.Styles?.Save();
    }
}
