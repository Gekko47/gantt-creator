namespace GanttCreator.Core;

/// <summary>Why a named-style base could not be resolved.</summary>
public enum GanttStyleResolutionRefusal
{
    /// <summary>The Type is outside the code-owned catalogue.</summary>
    UnknownType = 0,
    /// <summary>The Type has no named-style default and no valid custom style was supplied.</summary>
    NoDefaultStyle = 1,
    /// <summary>The selected style key is not available as a formatted style.</summary>
    StyleUnavailable = 2,
}

/// <summary>Resolved named-style defaults with validated per-row overrides applied.</summary>
public sealed record GanttResolvedStyle
{
    /// <summary>Initialises a resolved style value.</summary>
    /// <param name="styleKey">The resolved base named style.</param>
    /// <param name="fillColour">The resolved fill colour, or null when none.</param>
    /// <param name="strokeColour">The resolved stroke colour, or null when none.</param>
    /// <param name="textColour">The resolved label text colour, or null when none.</param>
    /// <param name="labelPosition">The resolved label position.</param>
    /// <param name="usedFallback">Whether the Type default replaced an unavailable style.</param>
    /// <param name="hatchBackgroundColour">The resolved pattern background, or null when none.</param>
    public GanttResolvedStyle(
        string styleKey,
        ColourHex? fillColour,
        ColourHex? strokeColour,
        ColourHex? textColour,
        GanttLabelPosition labelPosition,
        bool usedFallback,
        ColourHex? hatchBackgroundColour = null)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(styleKey);
        StyleKey = styleKey;
        FillColour = fillColour;
        StrokeColour = strokeColour;
        TextColour = textColour;
        LabelPosition = labelPosition;
        UsedFallback = usedFallback;
        HatchBackgroundColour = hatchBackgroundColour;
    }

    /// <summary>Gets the resolved base named style.</summary>
    public string StyleKey { get; }

    /// <summary>Gets the resolved fill colour.</summary>
    public ColourHex? FillColour { get; }

    /// <summary>Gets the resolved stroke colour.</summary>
    public ColourHex? StrokeColour { get; }

    /// <summary>Gets the resolved pattern background, or null when none (ADR-0077).</summary>
    public ColourHex? HatchBackgroundColour { get; }

    /// <summary>
    /// Gets the resolved label text colour, or <see langword="null"/> when the style
    /// declares none.
    /// </summary>
    /// <remarks>
    /// Carried, not defaulted: entity guide section 17 requires a delay event's
    /// label to be <c>DelayText</c> inside the body and <c>DefaultText</c> outside
    /// it, which is a statement about a colour that only the resolved style can
    /// carry. A <see langword="null"/> here means the style resolved no text colour,
    /// which is a different fact from "black" and is preserved as such — the same
    /// rule the fill and stroke members follow.
    /// </remarks>
    public ColourHex? TextColour { get; }

    /// <summary>Gets the resolved label position.</summary>
    public GanttLabelPosition LabelPosition { get; }

    /// <summary>Gets whether an unavailable style fell back to the Type default.</summary>
    public bool UsedFallback { get; }
}

/// <summary>Pure named-style and per-row override resolution.</summary>
public static class GanttStyleResolver
{
    /// <summary>
    /// Compatibility overload: resolves against an empty <see cref="GanttStyleRegistry"/>.
    /// A built-in type refuses there, because its style is a workbook-owned row and an empty
    /// registry means the configuration is damaged; a style-key type still reaches the code-owned
    /// preset fallback in <see cref="TrySelect"/>. No production caller remains; the registry
    /// overload below is the render path.
    /// </summary>
    /// <param name="type">The validated entity Type.</param>
    /// <param name="styleKey">The selected named style, or null.</param>
    /// <param name="fillColour">The explicit fill override, or null.</param>
    /// <param name="strokeColour">The explicit stroke override, or null.</param>
    /// <param name="textColour">The explicit text colour override, or null.</param>
    /// <param name="labelPosition">The explicit label override, or null.</param>
    /// <param name="resolved">The resolved style when successful.</param>
    /// <param name="refusal">The refusal when unsuccessful.</param>
    /// <returns><see langword="true"/> when a style was resolved.</returns>
    public static bool TryResolve(
        GanttEntityType type,
        string? styleKey,
        string? fillColour,
        string? strokeColour,
        string? textColour,
        GanttLabelPosition? labelPosition,
        out GanttResolvedStyle? resolved,
        out GanttStyleResolutionRefusal? refusal) =>
        TryResolve(
            type,
            GanttStyleRegistry.Empty,
            styleKey,
            fillColour,
            strokeColour,
            textColour,
            labelPosition,
            out resolved,
            out refusal);

    /// <summary>
    /// Resolves a style base from the catalogue registry, applying explicit per-row
    /// overrides.
    /// </summary>
    /// <remarks>
    /// The registry is the single source of truth for named styles. Resolution is
    /// three-path: an exact hit on <paramref name="styleKey"/>; otherwise a hit on
    /// the Type's <c>DefaultStyleKey</c>; otherwise a code-owned built-in preset
    /// for that Type's <c>DefaultStyleKey</c> (a blank key resolves there with
    /// <see cref="GanttResolvedStyle.UsedFallback"/> false; an unknown key
    /// resolves there with it true). When every path misses, the resolution is
    /// refused.
    /// </remarks>
    /// <param name="type">The validated entity Type.</param>
    /// <param name="registry">The catalogue style registry.</param>
    /// <param name="styleKey">The selected named style, or null.</param>
    /// <param name="fillColour">The explicit fill override, or null.</param>
    /// <param name="strokeColour">The explicit stroke override, or null.</param>
    /// <param name="textColour">The explicit text colour override, or null.</param>
    /// <param name="labelPosition">The explicit label override, or null.</param>
    /// <param name="resolved">The resolved style when successful.</param>
    /// <param name="refusal">The refusal when unsuccessful.</param>
    /// <returns><see langword="true"/> when a style was resolved.</returns>
    public static bool TryResolve(
        GanttEntityType type,
        GanttStyleRegistry registry,
        string? styleKey,
        string? fillColour,
        string? strokeColour,
        string? textColour,
        GanttLabelPosition? labelPosition,
        out GanttResolvedStyle? resolved,
        out GanttStyleResolutionRefusal? refusal)
    {
        ArgumentNullException.ThrowIfNull(registry);
        resolved = null;
        EntityTypeDefinition? definition = EntityTypeCatalog.GetDefinition(type);
        if (definition is null)
        {
            refusal = GanttStyleResolutionRefusal.UnknownType;
            return false;
        }

        if (!TrySelect(styleKey, definition, registry, out StyleBase selected))
        {
            refusal = styleKey is null
                ? GanttStyleResolutionRefusal.NoDefaultStyle
                : GanttStyleResolutionRefusal.StyleUnavailable;
            return false;
        }

        // The flag means "the row named a key that was not used". A built-in type still reports it,
        // because its StyleKey cell is a real but unusable choice. The Delineator is the one type
        // whose key is ignored BY DESIGN — it owns its preset — so it reports no substitution.
        bool keyIgnoredByDesign = definition.RequiresStyleKey && !definition.AcceptsRowStyleKey;
        bool usedFallback = styleKey is not null
            && !keyIgnoredByDesign
            && !string.Equals(selected.StyleKey, styleKey, StringComparison.Ordinal);

        // The text colour is validated on the same footing as fill and stroke: a
        // malformed catalogue value is an unavailable style, not a colour to be
        // silently dropped. Dropping it would reach the host as "no text colour",
        // which the Office adapter reads as "leave the font alone" — so a typo in
        // the catalogue would look like it worked while rendering the wrong text.
        if (!TryParseOptionalColour(selected.FillColour, out ColourHex? baseFill)
            || !TryParseOptionalColour(selected.StrokeColour, out ColourHex? baseStroke)
            || !TryParseOptionalColour(selected.TextColour, out ColourHex? baseText)
            || !TryParseOptionalColour(selected.HatchBackgroundColour, out ColourHex? baseBackground)
            || !TryParseOptionalColour(fillColour, out ColourHex? overrideFill)
            || !TryParseOptionalColour(strokeColour, out ColourHex? overrideStroke)
            || !TryParseOptionalColour(textColour, out ColourHex? overrideText))
        {
            refusal = GanttStyleResolutionRefusal.StyleUnavailable;
            return false;
        }

        resolved = new GanttResolvedStyle(
            selected.StyleKey,
            overrideFill ?? baseFill,
            overrideStroke ?? baseStroke,
            overrideText ?? baseText,
            labelPosition ?? selected.DefaultLabelPosition,
            usedFallback,
            baseBackground);
        refusal = null;
        return true;
    }

    /// <summary>
    /// A style base flattened from either source, so the resolution maths does not
    /// branch on where the style came from.
    /// </summary>
    private readonly record struct StyleBase(
        string StyleKey,
        string FillColour,
        string StrokeColour,
        string TextColour,
        string HatchBackgroundColour,
        GanttLabelPosition DefaultLabelPosition);

    private static bool TrySelect(
        string? styleKey,
        EntityTypeDefinition definition,
        GanttStyleRegistry registry,
        out StyleBase selected)
    {
        // A row key is honoured for every type that does not own its own line preset. The
        // Delineator is the only such type: it must carry a key but must render from
        // DefaultDelineator, because honouring a custom activity style gave the line no stroke and
        // rendered it invisible (owner report 2026-11-30). Every other type keeps the existing
        // cross-style contract — an As-Planned Activity row may name an As-Built Activity style.
        bool ownsOwnPreset = definition.RequiresStyleKey && !definition.AcceptsRowStyleKey;
        if (styleKey is not null
            && !ownsOwnPreset
            && registry.TryGet(styleKey, out GanttStyleDefinition? registered)
            && registered is not null)
        {
            selected = new StyleBase(
                registered.StyleKey,
                registered.FillColour ?? string.Empty,
                registered.StrokeColour ?? string.Empty,
                registered.TextColour ?? string.Empty,
                registered.HatchBackgroundColour ?? string.Empty,
                registered.DefaultLabelPosition.GetValueOrDefault(GanttLabelPosition.Auto));
            return true;
        }

        if (registry.TryGet(definition.DefaultStyleKey, out GanttStyleDefinition? typeDefault)
            && typeDefault is not null)
        {
            selected = new StyleBase(
                typeDefault.StyleKey,
                typeDefault.FillColour ?? string.Empty,
                typeDefault.StrokeColour ?? string.Empty,
                typeDefault.TextColour ?? string.Empty,
                typeDefault.HatchBackgroundColour ?? string.Empty,
                typeDefault.DefaultLabelPosition.GetValueOrDefault(GanttLabelPosition.Auto));
            return true;
        }

        // Built-in preset fallback for the two style-key types (Custom Activity,
        // Custom Milestone) when their named style was removed from the
        // workbook registry -- the user deleted the custom style the row was
        // using. The explicit row styleKey is not tried here: a
        // user-supplied-but-deleted style falls back to the type default, not
        // to an unrelated preset.
        //
        // This path is scoped to RequiresStyleKey types on purpose. Every other
        // type's style is a workbook-owned row whose absence means the
        // configuration sheet is damaged, and refusing that is the R2.7c rule:
        // a built-in type must never silently render as a code-owned preset
        // while the sheet is broken. The two style-key types are different --
        // their style is user-supplied by design, so its absence is an
        // expected state with a defined answer rather than a damaged sheet.
        if (definition.RequiresStyleKey
            && !string.IsNullOrEmpty(definition.DefaultStyleKey)
            && GanttCatalogues.TryGetPreset(definition.DefaultStyleKey, out GanttStylePreset? preset)
            && preset is not null)
        {
            selected = new StyleBase(
                preset.StyleKey,
                preset.FillColour ?? string.Empty,
                preset.StrokeColour ?? string.Empty,
                preset.TextColour ?? string.Empty,
                preset.HatchBackgroundColour,
                preset.DefaultLabelPosition);
            return true;
        }

        selected = default;
        return false;
    }

    private static bool TryParseOptionalColour(string? text, out ColourHex? colour)
    {
        colour = null;
        return text is null
            || text.Length == 0
            || ColourHex.TryParse(text, out colour);
    }
}

/// <summary>Style-change operations that preserve the approved per-row override rule.</summary>
public static class GanttStyleChange
{
    /// <summary>
    /// Returns the row cells after changing StyleKey and clearing all per-row
    /// formatting overrides. Re-selecting the row's current style key is a no-op:
    /// the overrides are kept, because the style did not change and clearing them
    /// would discard the user's explicit per-row formatting.
    /// </summary>
    /// <param name="row">The existing row.</param>
    /// <param name="newStyleKey">The new named style key.</param>
    /// <returns>The row with new style and empty override cells, or the unchanged
    /// row when the style key is the same.</returns>
    public static GanttRowDto ChangeStyleKey(GanttRowDto row, string? newStyleKey)
    {
        ArgumentNullException.ThrowIfNull(row);
        return string.Equals(newStyleKey, row.StyleKey, StringComparison.Ordinal)
            ? row
            : ApplyStyleKey(row, newStyleKey);
    }

    /// <summary>Writes the new style key and empties every per-row override cell.</summary>
    /// <param name="row">The existing row.</param>
    /// <param name="newStyleKey">The new named style key.</param>
    /// <returns>The row with new style and empty override cells.</returns>
    private static GanttRowDto ApplyStyleKey(GanttRowDto row, string? newStyleKey) =>
        row with
        {
            StyleKeyCell = newStyleKey is null ? GanttCells.Empty<string>() : GanttCells.Value(newStyleKey),
            LabelPositionCell = GanttCells.Empty<string>(),
            FillColourCell = GanttCells.Empty<string>(),
            StrokeColourCell = GanttCells.Empty<string>(),
        };
}
