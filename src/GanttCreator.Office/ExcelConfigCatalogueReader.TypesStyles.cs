using GanttCreator.Core;

namespace GanttCreator.Office;

public partial class ExcelConfigCatalogueReader
{
    /// <summary>
    /// Validates the <c>tblGanttTypes</c> rows against the projected
    /// <see cref="EntityTypeCatalog"/> rows (ADR-0007 D2/D7).
    /// </summary>
    /// <param name="rows">The body rows.</param>
    /// <returns>The first mismatch, or <see langword="null"/> when valid.</returns>
    private static ConfigReadRefusalReason? ValidateTypes(List<object?[]> rows)
    {
        if (rows.Count != GanttCatalogues.TypeRows.Count)
        {
            return ConfigReadRefusalReason.RowCountMismatch;
        }

        for (int index = 0; index < rows.Count; index++)
        {
            GanttTypeCatalogueRow expected = GanttCatalogues.TypeRows[index];
            string[] expectedCells =
            [
                expected.TypeName,
                expected.DisplayName,
                expected.Kind,
                expected.DateMode,
                expected.DefaultStyleKey,
                expected.ColourCapability,
                expected.RequiresStyleKey,
                expected.AllowedLabelPositions,
            ];
            if (!RowMatches(rows[index], expectedCells))
            {
                return ConfigReadRefusalReason.CatalogueMismatch;
            }
        }

        return null;
    }

    /// <summary>
    /// Validates the <c>tblGanttStyles</c> built-in rows against the
    /// resolved Core presets (ADR-0007 D7). Additional user rows after the
    /// built-ins are permitted (ADR-0007 D4).
    /// </summary>
    /// <param name="rows">The body rows.</param>
    /// <param name="styles">The projected style registry on success.</param>
    /// <returns>The first mismatch, or <see langword="null"/> when valid.</returns>
    private static ConfigReadRefusalReason? ValidateStyles(
        List<object?[]> rows,
        out GanttStyleRegistry? styles)
    {
        styles = null;
        if (rows.Count < GanttCatalogues.StylePresets.Count)
        {
            return ConfigReadRefusalReason.RowCountMismatch;
        }

        for (int index = 0; index < GanttCatalogues.StylePresets.Count; index++)
        {
            GanttStylePreset preset = GanttCatalogues.StylePresets[index];
            if (rows[index].Length < GanttCatalogues.StylesHeaders.Length)
            {
                return ConfigReadRefusalReason.RowCountMismatch;
            }

            // Colour format first. A malformed colour is the more specific
            // finding, and with exact-match first BadColourFormat would be
            // unreachable for every style row (a malformed colour can never
            // equal a valid catalogue colour). Empty is permitted: the
            // stroke and fill tokens are optional for several presets.
            foreach (int colourColumn in new[] { 2, 3, 7, 15 })
            {
                string colourText = ToText(rows[index][colourColumn]);
                if (colourText.Length > 0 && !GanttColourToken.IsValidHex(colourText))
                {
                    return ConfigReadRefusalReason.BadColourFormat;
                }
            }

            // Columns 2 (FillColour) and 3 (StrokeColour) are editable colour
            // cells: `WriteTheme` writes user-edited colours there, so they
            // must not be compared against the preset's original values.
            // They are already validated for colour format above (columns 2,
            // 3, 7 are checked for valid hex). Only text cells that cannot
            // be edited — StyleKey (col 0), DisplayName (col 1), HatchPattern
            // (col 4) — are compared exactly against the preset.
            //
            // Column 14 (StrokeDash) is projected rather than exact-matched
            // for the one built-in style whose dash the user may change: the
            // delineator's line type, so `WriteTheme` writes the chosen dash
            // there. Every other built-in style's dash is code-owned and is
            // still compared exactly against the preset. A row carrying a
            // dash the reader cannot parse is a refusal, not a silent
            // fallback to the preset.
            (int column, string expected)[] textCells =
            [
                (0, preset.StyleKey),
                (1, preset.DisplayName),
                (4, preset.HatchPattern.ToString()),
            ];
            foreach ((int column, string expected) in textCells)
            {
                if (!CellMatches(rows[index][column], expected))
                {
                    return ConfigReadRefusalReason.CatalogueMismatch;
                }
            }

            GanttStrokeDash rowDash = preset.StrokeDash;
            if (GanttStyleDashPolicy.IsUserEditable(preset.StyleKey))
            {
                if (!Enum.TryParse(
                    ToText(rows[index][14]),
                    ignoreCase: false,
                    out GanttStrokeDash parsedDash)
                    || !Enum.IsDefined(parsedDash))
                {
                    return ConfigReadRefusalReason.CatalogueMismatch;
                }

                rowDash = parsedDash;
            }
            else if (!CellMatches(rows[index][14], preset.StrokeDash.ToString()))
            {
                return ConfigReadRefusalReason.CatalogueMismatch;
            }

            double[] expectedNumbers =
            [
                preset.HatchPitchPt,
                preset.HatchLinePt,
                preset.StandardOutlinePt,
                preset.ActivityHeightPt,
                preset.MilestoneSizePt,
            ];

            // The numeric columns are not contiguous: TextColour (7) sits
            // between HatchLinePt (6) and StandardOutlinePt (8), and
            // MilestoneSizePt (10) closes the original row. See StylesHeaders.
            int[] numberColumns = [5, 6, 8, 9, 10];
            for (int column = 0; column < expectedNumbers.Length; column++)
            {
                if (!CellMatchesDouble(rows[index][numberColumns[column]], expectedNumbers[column]))
                {
                    return ConfigReadRefusalReason.CatalogueMismatch;
                }
            }

            string[] capabilityCells =
            [
                preset.DefaultLabelPosition.ToString(),
                string.Join(
                    " ",
                    preset.AllowedLabelPositions
                        .Select(position => position.ToString())
                        .OrderBy(name => name, StringComparer.Ordinal)),
                preset.ColourCapability.ToString(),
            ];
            for (int column = 0; column < capabilityCells.Length; column++)
            {
                if (!CellMatches(rows[index][11 + column], capabilityCells[column]))
                {
                    return ConfigReadRefusalReason.CatalogueMismatch;
                }
            }
        }

        HashSet<string> seenStyleKeys = GanttCatalogues.StylePresets
            .Select(preset => preset.StyleKey)
            .ToHashSet(StringComparer.Ordinal);
        for (int index = GanttCatalogues.StylePresets.Count; index < rows.Count; index++)
        {
            if (ValidateUserStyleCapabilities(rows[index]) is { } userStyleRefusal)
            {
                return userStyleRefusal;
            }

            string styleKey = ToText(rows[index][0]);
            if (styleKey.Length == 0 || !seenStyleKeys.Add(styleKey))
            {
                return ConfigReadRefusalReason.ValueOutOfRange;
            }
        }

        List<GanttStyleDefinition> definitions = [];
        for (int index = 0; index < GanttCatalogues.StylePresets.Count; index++)
        {
            GanttStylePreset preset = GanttCatalogues.StylePresets[index];
            // Columns 2 (FillColour), 3 (StrokeColour), and 7 (TextColour) are
            // editable colour cells: WriteTheme writes user-edited colours
            // there, so Read() must project them from the row rather than from
            // the code-owned preset defaults. Column 14 (StrokeDash) is
            // projected for the one style whose dash the user may change: the
            // delineator's line type. Columns 0, 1, 4, 11, 12, 13 are
            // exact-matched against the preset above, so using preset.* for
            // those is safe.
            GanttStrokeDash rowDash = preset.StrokeDash;
            if (GanttStyleDashPolicy.IsUserEditable(preset.StyleKey)
                && Enum.TryParse(
                    ToText(rows[index][14]),
                    ignoreCase: false,
                    out GanttStrokeDash parsedDash)
                && Enum.IsDefined(parsedDash))
            {
                rowDash = parsedDash;
            }

            definitions.Add(new GanttStyleDefinition(
                preset.StyleKey,
                preset.AllowedLabelPositions,
                preset.ColourCapability,
                preset.DefaultLabelPosition,
                ToText(rows[index][2]),
                ToText(rows[index][3]),
                ToText(rows[index][7]),
                preset.HatchPattern,
                preset.HatchPitchPt,
                preset.HatchLinePt,
                preset.StandardOutlinePt,
                preset.ActivityHeightPt,
                preset.MilestoneSizePt,
                DisplayName: null,
                StrokeDash: rowDash,
                HatchBackgroundColour: ToText(rows[index][15])));
        }

        for (int index = GanttCatalogues.StylePresets.Count; index < rows.Count; index++)
        {
            object?[] row = rows[index];
            HashSet<GanttLabelPosition> allowed = [.. ToText(row[12])
                .Split(' ', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
                .Select(text => Enum.Parse<GanttLabelPosition>(text, ignoreCase: false))];
            EntityColourCapability colour = Enum.Parse<EntityColourCapability>(ToText(row[13]), ignoreCase: false);
            // R2.7c: project the resolved columns the user row already validated.
            // Without this a user-authored style has capabilities but no formatting,
            // so the resolver cannot render it (R5.6a's Refresh gate).
            definitions.Add(new GanttStyleDefinition(
                ToText(row[0]),
                allowed,
                colour,
                Enum.Parse<GanttLabelPosition>(ToText(row[11]), ignoreCase: false),
                ToText(row[2]),
                ToText(row[3]),
                ToText(row[7]),
                Enum.Parse<GanttHatchPattern>(ToText(row[4]), ignoreCase: false),
                ToDouble(row[5]),
                ToDouble(row[6]),
                ToDouble(row[8]),
                ToDouble(row[9]),
                ToDouble(row[10]),
                ToText(row[1]),
                Enum.Parse<GanttStrokeDash>(ToText(row[14]), ignoreCase: false),
                ToText(row[15])));
        }

        styles = new GanttStyleRegistry(definitions);
        return null;
    }

    private static ConfigReadRefusalReason? ValidateUserStyleCapabilities(object?[] row)
    {
        if (row.Length < GanttCatalogues.StylesHeaders.Length)
        {
            return ConfigReadRefusalReason.RowCountMismatch;
        }

        string defaultText = ToText(row[11]);
        if (!Enum.TryParse(defaultText, ignoreCase: false, out GanttLabelPosition defaultPosition)
            || !Enum.IsDefined(defaultPosition))
        {
            return ConfigReadRefusalReason.ValueOutOfRange;
        }

        string[] allowedTexts = ToText(row[12])
            .Split(' ', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
        if (allowedTexts.Length == 0)
        {
            return ConfigReadRefusalReason.ValueOutOfRange;
        }

        HashSet<GanttLabelPosition> allowed = [];
        foreach (string allowedText in allowedTexts)
        {
            if (!Enum.TryParse(allowedText, ignoreCase: false, out GanttLabelPosition position)
                || !Enum.IsDefined(position)
                || !allowed.Add(position))
            {
                return ConfigReadRefusalReason.ValueOutOfRange;
            }
        }

        // R2.7c: the resolved columns are validated here, not only projected later.
        // Without this a user row carrying a negative metric or a lowercase colour
        // would be projected as 0/empty and render as a silent blank style.
        return !TryReadUserStyleMetrics(row, out double[]? metrics)
            || metrics.Any(value => value < 0)
            || !IsOptionalUppercaseColour(ToText(row[2]))
            || !IsOptionalUppercaseColour(ToText(row[3]))
            || !IsOptionalUppercaseColour(ToText(row[7]))
            || !Enum.TryParse(ToText(row[4]), ignoreCase: false, out GanttHatchPattern hatchPattern)
            || !Enum.IsDefined(hatchPattern)
            || !Enum.TryParse(ToText(row[14]), ignoreCase: false, out GanttStrokeDash strokeDash)
            || !Enum.IsDefined(strokeDash)
            || !allowed.Contains(defaultPosition)
            || !Enum.TryParse(ToText(row[13]), ignoreCase: false, out EntityColourCapability colourCapability)
            || !IsKnownColourCapability(colourCapability)
            ? ConfigReadRefusalReason.ValueOutOfRange
            : null;
    }

    /// <summary>
    /// Reads the five numeric style columns of a user row in contract order:
    /// HatchPitchPt, HatchLinePt, StandardOutlinePt, ActivityHeightPt, and
    /// MilestoneSizePt.
    /// </summary>
    /// <param name="row">The user style row.</param>
    /// <param name="metrics">The five finite metric values.</param>
    /// <returns><see langword="true"/> when every column is a finite number.</returns>
    private static bool TryReadUserStyleMetrics(object?[] row, out double[] metrics)
    {
        int[] columns = [5, 6, 8, 9, 10];
        metrics = new double[columns.Length];
        for (int index = 0; index < columns.Length; index++)
        {
            if (!TryCellDouble(row[columns[index]], out metrics[index]))
            {
                metrics = [];
                return false;
            }
        }

        return true;
    }

    /// <summary>
    /// Returns whether a resolved style colour is empty or uppercase
    /// <c>#RRGGBB</c>, matching <c>GanttStyleDefinition.ValidateFormatting</c>
    /// and the built-in preset contract. <see cref="GanttColourToken.IsValidHex"/>
    /// is the shared rule: <c>ColourHex.TryParse</c> would additionally accept a
    /// <c>#RRGGBBAA</c> form and surrounding whitespace, which the registry then
    /// rejects at construction, turning a typed refusal into a thrown exception.
    /// </summary>
    /// <param name="text">The cell text.</param>
    /// <returns><see langword="true"/> when the colour is empty or well-formed.</returns>
    private static bool IsOptionalUppercaseColour(string text) =>
        text.Length == 0 || GanttColourToken.IsValidHex(text);

    private static bool IsKnownColourCapability(EntityColourCapability capability)
    {
        const EntityColourCapability known =
            EntityColourCapability.Fill | EntityColourCapability.Stroke |
            EntityColourCapability.Hatch | EntityColourCapability.StyleDefined;
        return (capability & ~known) == EntityColourCapability.None;
    }

    /// <summary>
    /// Validates the <c>tblGanttMetrics</c> rows against the code-owned
    /// tokens: exact names and defaults, every value finite and inside its
    /// valid range (ADR-0007 D2).
    /// </summary>
    /// <param name="rows">The body rows.</param>
    /// <returns>The first mismatch, or <see langword="null"/> when valid.</returns>
    private static ConfigReadRefusalReason? ValidateMetrics(List<object?[]> rows)
    {
        if (rows.Count != GanttCatalogues.Metrics.Count)
        {
            return ConfigReadRefusalReason.RowCountMismatch;
        }

        for (int index = 0; index < rows.Count; index++)
        {
            GanttMetricToken metric = GanttCatalogues.Metrics[index];
            object?[] row = rows[index];
            if (row.Length < GanttCatalogues.MetricsHeaders.Length)
            {
                return ConfigReadRefusalReason.RowCountMismatch;
            }

            if (!CellMatches(row[0], metric.Name))
            {
                return ConfigReadRefusalReason.CatalogueMismatch;
            }

            if (!TryCellDouble(row[1], out double @default)
                || !TryCellDouble(row[2], out double minimum)
                || !TryCellDouble(row[3], out double maximum))
            {
                return ConfigReadRefusalReason.ValueOutOfRange;
            }

            // Internal consistency first (a tampered range is a range
            // refusal, not a drift finding). The DefaultValue column is
            // editable by theme edits (R5.6) — only Minimum and Maximum must
            // match the code-owned token exactly.
            if (minimum > maximum || @default < minimum || @default > maximum)
            {
                return ConfigReadRefusalReason.ValueOutOfRange;
            }

            if (minimum != metric.Minimum
                || maximum != metric.Maximum)
            {
                return ConfigReadRefusalReason.CatalogueMismatch;
            }
        }

        return null;
    }
}
