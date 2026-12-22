using OpenXmlKit.Word;

// The guarantee the whole emitter layer is built on.
//
// Word treats a properties element whose children are out of their CT_* schema sequence as a
// corrupt document: it offers to "repair" it on open, and repairing strips the formatting. The
// estate deals with this by hand — Excelsior appends in a memorised order, OpenXmlHtml appends in
// a convenient order and re-sorts afterwards (ReorderCellProperties) — and both carry comments
// explaining the sequence to the next reader.
//
// None of that is necessary, because the SDK already knows every sequence: assigning through a
// typed property goes via OpenXmlCompositeElement.SetElement, which places the child at its
// schema position. Append does not, which is why Append-based code has to know the order.
//
// So OpenXmlKit's rule is: property containers are populated through typed properties, never
// through Append. These tests are what makes that rule safe to rely on — if an SDK upgrade ever
// regresses the behaviour, this fails rather than shipping documents Word calls corrupt.
#pragma warning disable IDE0017 // assignment order is the subject of these tests
public class SchemaOrderTests
{
    [Test]
    public async Task RunProperties_AssignedInReverse_EmitInSchemaOrder()
    {
        var properties = new W.RunProperties
        {
            VerticalTextAlignment = new()
            {
                Val = W.VerticalPositionValues.Superscript
            },
            Shading = new()
            {
                Val = W.ShadingPatternValues.Clear,
                Fill = "FFFF00"
            },
            Underline = new()
            {
                Val = W.UnderlineValues.Single
            },
            FontSize = new()
            {
                Val = "24"
            },
            Color = new()
            {
                Val = "FF0000"
            },
            Strike = new(),
            SmallCaps = new(),
            Italic = new(),
            Bold = new(),
            RunFonts = new()
            {
                Ascii = "Calibri"
            }
        };

        await Assert.That(
            LocalNames(properties))
            .IsEquivalentTo(["rFonts", "b", "i", "smallCaps", "strike", "color", "sz", "u", "shd", "vertAlign"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task TableCellProperties_AssignedInReverse_EmitInSchemaOrder()
    {
        var properties = new W.TableCellProperties
        {
            TableCellVerticalAlignment = new()
            {
                Val = W.TableVerticalAlignmentValues.Center
            },
            TableCellMargin = new(),
            Shading = new()
            {
                Val = W.ShadingPatternValues.Clear,
                Fill = "E0E8F2"
            },
            TableCellBorders = new(),
            VerticalMerge = new()
            {
                Val = W.MergedCellValues.Restart
            },
            GridSpan = new()
            {
                Val = 2
            },
            TableCellWidth = new()
            {
                Width = "5000",
                Type = W.TableWidthUnitValues.Pct
            }
        };

        await Assert.That(
            LocalNames(properties))
            .IsEquivalentTo(["tcW", "gridSpan", "vMerge", "tcBorders", "shd", "tcMar", "vAlign"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task ParagraphProperties_AssignedInReverse_EmitInSchemaOrder()
    {
        var properties = new W.ParagraphProperties
        {
            Justification = new()
            {
                Val = W.JustificationValues.Center
            },
            Indentation = new()
            {
                Left = "720"
            },
            SpacingBetweenLines = new()
            {
                After = "120"
            },
            Shading = new()
            {
                Val = W.ShadingPatternValues.Clear,
                Fill = "EEEEEE"
            },
            ParagraphBorders = new(),
            KeepNext = new(),
            ParagraphStyleId = new()
            {
                Val = "Heading1"
            }
        };

        await Assert.That(
            LocalNames(properties))
            .IsEquivalentTo([
                "pStyle",
                "keepNext",
                "pBdr",
                "shd",
                "spacing",
                "ind",
                "jc"
            ], CollectionOrdering.Matching);
    }

    [Test]
    public async Task TableProperties_AssignedInReverse_EmitInSchemaOrder()
    {
        var properties = new W.TableProperties
        {
            TableLook = new()
            {
                Val = "04A0"
            },
            TableCellMarginDefault = new(),
            TableLayout = new()
            {
                Type = W.TableLayoutValues.Fixed
            },
            TableBorders = new(),
            TableWidth = new()
            {
                Width = "5000",
                Type = W.TableWidthUnitValues.Pct
            },
            TableStyle = new()
            {
                Val = "TableGrid"
            }
        };

        await Assert.That(
            LocalNames(properties))
            .IsEquivalentTo([
                "tblStyle",
                "tblW",
                "tblBorders",
                "tblLayout",
                "tblCellMar",
                "tblLook"
            ], CollectionOrdering.Matching);
    }

    [Test]
    public async Task Style_AssignedInReverse_EmitInSchemaOrder()
    {
        var style = new W.Style
        {
            StyleRunProperties = new(),
            StyleParagraphProperties = new(),
            PrimaryStyle = new(),
            UIPriority = new()
            {
                Val = 39
            },
            NextParagraphStyle = new()
            {
                Val = "Normal"
            },
            BasedOn = new()
            {
                Val = "Normal"
            },
            StyleName = new()
            {
                Val = "Heading 1"
            }
        };

        await Assert.That(
            LocalNames(style))
            .IsEquivalentTo([
                "name",
                "basedOn",
                "next",
                "uiPriority",
                "qFormat",
                "pPr",
                "rPr"
            ], CollectionOrdering.Matching);
    }

    [Test]
    public async Task Append_PreservesInsertionOrder_WhichIsWhyItIsNotUsed()
    {
        // The counterexample. This is the behaviour that forces every Append-based caller in the
        // estate to know the sequence; it is documented here so the rule above has a reason
        // attached rather than being folklore.
        var properties = new W.RunProperties();
        properties.Append(
            new W.VerticalTextAlignment
            {
                Val = W.VerticalPositionValues.Superscript
            });
        properties.Append(
            new W.Underline
            {
                Val = W.UnderlineValues.Single
            });
        properties.Append(new W.Bold());
        properties.Append(
            new W.RunFonts
            {
                Ascii = "Calibri"
            });

        await Assert.That(
            LocalNames(properties))
            .IsEquivalentTo([
                "vertAlign",
                "u",
                "b",
                "rFonts"
            ], CollectionOrdering.Matching);
    }

    [Test]
    public async Task SectionPropertiesArePlacedRatherThanAppended()
    {
        // sectPr is the one properties container with no typed properties to assign through:
        // header and footer references repeat, so the SDK generates none. Appending is therefore
        // the only option the SDK offers, and appending is wrong as soon as sectPr holds a child
        // this library does not model.
        using var stream = new MemoryStream();
        using (var document = Document.Create(stream))
        {
            document.Body.Paragraph("text");
            var section = document.Body.Section;

            section.ToOpenXml()
                .Append(
                    new W.PageBorders(
                        new W.TopBorder
                        {
                            Val = W.BorderValues.Single,
                            Size = 4
                        }));

            section.PageSetup.PageWidth = Length.FromInches(8.5);
            section.PageSetup.PageHeight = Length.FromInches(11);
        }

        DocumentAssert.IsValid(stream.ToArray());

        using var read = DocumentView.Open(stream.ToArray());
        var properties = read.MainPart.Document!.Body!.GetFirstChild<W.SectionProperties>()!;

        // pgSz precedes pgBorders in CT_SectPr, and did not before this was pinned.
        await Assert.That(LocalNames(properties)).IsEquivalentTo(["pgSz", "pgBorders"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task HeaderReferencesStillLeadTheSection()
    {
        using var document = Document.Create();
        var section = document.Body.Section;
        section.PageSetup.PageWidth = Length.FromInches(8.5);
        section.AddHeader().AddParagraph("header");

        var bytes = DocumentAssert.IsValid(document);

        using var read = DocumentView.Open(bytes);
        var properties = read.MainPart.Document!.Body!.GetFirstChild<W.SectionProperties>()!;
        await Assert.That(LocalNames(properties).First()).IsEqualTo("headerReference");
    }

    [Test]
    public void ShippedTableIsUpToDate()
    {
        var path = TablePath();
        var expected = SchemaOrderTable.Generate();
        var actual = File.Exists(path) ? File.ReadAllText(path) : "";

        if (Normalise(actual) == Normalise(expected))
        {
            return;
        }

        // Written rather than merely reported, on the same terms as the alias props: bringing it up
        // to date is re-running the suite and reading the diff. The point of generating it at all
        // is that a table maintained by hand goes stale silently, so noticing has to be automatic.
        File.WriteAllText(path, expected);
        Assert.Fail(
            $"The schema order table was out of date and has been regenerated at {path}. " +
            "Review the diff and re-run.");
    }

    [Test]
    public async Task TheTableAgreesWithTheSdk()
    {
        // The table is generated from the SDK's schema data, so the guard that matters is whether
        // it still agrees with the SDK itself. Assigning through a typed property goes via
        // SetElement, which places the child at its schema position — so the SDK will answer the
        // question directly for every container it emits typed properties for, and this asks it.
        var containers = 0;
        var children = 0;

        foreach (var type in typeof(W.Paragraph).Assembly.GetTypes())
        {
            if (!type.IsPublic ||
                type.IsAbstract ||
                type.Namespace != typeof(W.Paragraph).Namespace ||
                !typeof(OpenXmlCompositeElement).IsAssignableFrom(type) ||
                type.GetConstructor(Type.EmptyTypes) == null)
            {
                continue;
            }

            var typed = type.GetProperties()
                .Where(_ => _.CanWrite && _.GetIndexParameters().Length == 0)
                .Where(_ => typeof(OpenXmlElement).IsAssignableFrom(_.PropertyType))
                .Where(_ => !_.PropertyType.IsAbstract && _.PropertyType.GetConstructor(Type.EmptyTypes) != null)
                .ToList();
            if (typed.Count < 2)
            {
                continue;
            }

            var container = (OpenXmlCompositeElement) Activator.CreateInstance(type)!;

            // Assigned in reverse, so a table that merely echoed insertion order would not pass.
            foreach (var property in Enumerable.Reverse(typed))
            {
                property.SetValue(container, Activator.CreateInstance(property.PropertyType));
            }

            var positions = container.ChildElements
                .Select(_ => SchemaOrder.IndexOf(container, _))
                .ToList();
            if (positions.All(_ => _ < 0))
            {
                // A container the table has no entry for — one the SDK models as a choice, where
                // there is no order to state.
                continue;
            }

            await Assert.That(positions).DoesNotContain(-1).Because(type.Name);
            await Assert.That(positions).IsInOrder().Because(type.Name);
            containers++;
            children += positions.Count;
        }

        Console.WriteLine($"COVERAGE {children} children across {containers} containers");

        // The containers with no typed properties at all are the ones the table exists for, and
        // the SDK cannot be asked about those — they are covered by the written-out checks below.
        await Assert.That(containers).IsGreaterThan(50);
    }

    [Test]
    public async Task TheTableAgreesWithTheSequencesThisLibraryReliesOn()
    {
        // Spot checks written from the specification rather than from the generator, so a bad
        // regeneration is caught by something that read the order independently.
        await Assert.That(
            SchemaOrder.IndexOf(new W.SectionProperties(), new W.PageSize()))
            .IsLessThan(SchemaOrder.IndexOf(new W.SectionProperties(), new W.PageBorders()));

        await Assert.That(
            SchemaOrder.IndexOf(new W.TableCellProperties(), new W.GridSpan()))
            .IsLessThan(SchemaOrder.IndexOf(new W.TableCellProperties(), new W.VerticalMerge()));

        // The case the SDK's own typed properties cannot reach: documentProtection is the
        // thirty-fifth child of CT_Settings, and the generator stops emitting them at twenty-one.
        await Assert.That(
            SchemaOrder.IndexOf(new W.Settings(), new W.DocumentProtection()))
            .IsGreaterThan(SchemaOrder.IndexOf(new W.Settings(), new W.Zoom()));
        await Assert.That(
            SchemaOrder.IndexOf(new W.Settings(), new W.DocumentProtection()))
            .IsLessThan(SchemaOrder.IndexOf(new W.Settings(), new W.Compatibility()));
    }

    [Test]
    public async Task PlaceInsertsIntoALongSequenceTheSdkGivesNoTypedPropertyFor()
    {
        // What a caller hand-maintains a list of thirty-four types to do today.
        // In the sequence the schema states, as a real settings part would be.
        var settings = new W.Settings();
        settings.AppendChild(new W.DefaultTabStop { Val = 720 });
        settings.AppendChild(new W.Compatibility());
        settings.AppendChild(new W.Rsids());

        SchemaOrder.Place(
            settings,
            new W.DocumentProtection
            {
                Edit = W.DocumentProtectionValues.ReadOnly,
                Enforcement = true
            });

        await Assert.That(
            LocalNames(settings))
            .IsEquivalentTo(["documentProtection", "defaultTabStop", "compat", "rsids"], CollectionOrdering.Matching);
    }

    [Test]
    public async Task PlaceReplacesRatherThanDuplicating()
    {
        var properties = new W.SectionProperties();
        SchemaOrder.Place(properties, new W.PageSize { Width = 100U });
        SchemaOrder.Place(properties, new W.PageSize { Width = 200U });

        await Assert.That(LocalNames(properties)).IsEquivalentTo(["pgSz"], CollectionOrdering.Matching);
        await Assert.That(properties.GetFirstChild<W.PageSize>()!.Width!.Value).IsEqualTo(200U);
    }

    [Test]
    public async Task AChildTheSequenceDoesNotMentionIsAppended()
    {
        // A choice imposes no order, so there is nothing to place against and nothing lost by
        // appending — which is what the SDK would have done anyway.
        var properties = new W.SectionProperties();
        properties.AppendChild(new W.PageSize());
        SchemaOrder.Place(properties, new W.Bold());

        await Assert.That(LocalNames(properties)).IsEquivalentTo(["pgSz", "b"], CollectionOrdering.Matching);
    }

    static string Normalise(string value) =>
        value.ReplaceLineEndings("\n").TrimEnd();

    static string TablePath()
    {
        var directory = new DirectoryInfo(AppContext.BaseDirectory);
        while (directory != null &&
               !Directory.Exists(Path.Combine(directory.FullName, "OpenXmlKit", "Word")))
        {
            directory = directory.Parent;
        }

        if (directory == null)
        {
            throw new DirectoryNotFoundException("Could not find the source directory from the test output directory.");
        }

        return Path.Combine(directory.FullName, "OpenXmlKit", "Word", "SchemaOrder.Table.cs");
    }

    static List<string> LocalNames(OpenXmlElement element) =>
        element.ChildElements.Select(_ => _.LocalName).ToList();
}
