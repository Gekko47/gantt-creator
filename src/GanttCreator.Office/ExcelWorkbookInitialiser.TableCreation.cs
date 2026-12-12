using System.Globalization;
using GanttCreator.Core;
using Microsoft.Office.Interop.Excel;
using Excel = Microsoft.Office.Interop.Excel;

namespace GanttCreator.Office;

public partial class ExcelWorkbookInitialiser
{
    /// <summary>
    /// Writes the <c>tblGanttData</c> header row from the Core schema, in the
    /// exact contract order, as one array assignment (one COM call).
    /// </summary>
    /// <param name="target">The Gantt worksheet.</param>
    private void WriteHeaderRow(Worksheet target)
    {
        IReadOnlyList<GanttTableColumn> columns =
            GanttTableSchema.Default.Columns;
        // CA1814: Excel's Range.Value2 accepts only a rectangular object
        // array (a COM SAFEARRAY of VARIANT); a jagged array does not marshal
        // to it. The multidimensional form is the requirement, not a style
        // choice.
#pragma warning disable CA1814
        object[,] values = new object[1, columns.Count];
        for (int index = 0; index < columns.Count; index++)
        {
            values[0, index] = columns[index].Name;
        }

        Excel.Range headerRange = GetHeaderRange(target, columns.Count);
        headerRange.Value2 = values;
#pragma warning restore CA1814
    }

    /// <summary>
    /// Hides the schema's engine columns BEFORE the header row is written, so no engine
    /// column name is ever painted at a visible width.
    /// </summary>
    /// <param name="target">The Gantt worksheet.</param>
    /// <remarks>
    /// <para>
    /// <b>Why the order matters.</b> The header row carries every schema name, including
    /// the engine columns, and <see cref="ApplyColumnPresentation"/> only hides them after
    /// the table has been added and presented. Between the two, the host paints those
    /// names at the sheet's default column width — a visible flash of the whole schema
    /// (live report 2026-11-15: "i briefly see all the table headings before they are
    /// hidden"). Hiding the columns first makes the header write invisible exactly where
    /// it should be invisible; the presentation pass still owns the locked state and
    /// every other column's visibility.
    /// </para>
    /// <para>
    /// Read-before-write, like the presentation pass: a column the host already reports
    /// hidden is not rewritten, so a converged sheet stays clean. The columns are
    /// addressed by the same schema-index arithmetic the presentation pass uses, from
    /// <see cref="GanttSheetLayout.TableOriginColumnIndex"/>, so the two cannot drift.
    /// </para>
    /// </remarks>
    private void HideSchemaHiddenColumns(Worksheet target) => ApplySchemaHiddenState(target, hidden: true);

    /// <summary>
    /// Unhides the schema's engine columns, undoing <see cref="HideSchemaHiddenColumns"/>
    /// on the rollback path.
    /// </summary>
    /// <param name="target">The Gantt worksheet.</param>
    private void RestoreSchemaHiddenColumns(Worksheet target) => ApplySchemaHiddenState(target, hidden: false);

    /// <summary>Writes <paramref name="hidden"/> onto every column the schema hides.</summary>
    /// <param name="target">The Gantt worksheet.</param>
    /// <param name="hidden">Whether the engine columns must be hidden.</param>
    private void ApplySchemaHiddenState(Worksheet target, bool hidden)
    {
        IReadOnlyList<GanttTableColumn> schema = GanttTableSchema.Default.Columns;
        for (int index = 0; index < schema.Count; index++)
        {
            if (!schema[index].IsHidden)
            {
                continue;
            }

            Excel.Range? column = GetWorksheetColumn(
                target,
                GanttSheetLayout.TableOriginColumnIndex + index);
            if (column is null || ReadColumnHidden(column) == hidden)
            {
                continue;
            }

            column.Hidden = hidden;
        }
    }

    /// <summary>
    /// Turns the window's gridlines off, so the chart's own frame is the only ruling on
    /// the sheet.
    /// </summary>
    /// <param name="application">The running Excel application.</param>
    /// <remarks>
    /// <para>
    /// A WINDOW setting, not a workbook one: the chart is a composed surface, and empty
    /// cells inside the frame would otherwise carry Excel's own grid through it. The
    /// owner asked for it on Initialise (2026-11-15) because the frame is now one clean
    /// border and the sheet's grid lines were the remaining ruling inside it.
    /// </para>
    /// <para>
    /// Read first, so a window that already hides them is not rewritten, and a host that
    /// reports no window is left alone rather than failed on. It runs only on the success
    /// path, so a refused Initialise leaves the user's view untouched.
    /// </para>
    /// </remarks>

    /// <summary>
    /// Turns the window's gridlines off, so the chart's own frame is the only ruling on
    /// the sheet.
    /// </summary>
    /// <remarks>
    /// <para>
    /// A WINDOW setting, not a workbook one: the chart is a composed surface, and empty
    /// cells inside the frame would otherwise carry Excel's own grid through it. The
    /// owner asked for it on Initialise (2026-11-15) because the frame is now one clean
    /// border and the sheet's grid lines were the remaining ruling inside it.
    /// </para>
    /// <para>
    /// Read first, so a window that already hides them is not rewritten, and a host that
    /// reports no window is left alone rather than failed on. It runs only on the success
    /// path, so a refused Initialise leaves the user's view untouched.
    /// </para>
    /// </remarks>
    private void HideGridlines(Application application)
    {
        if (GetActiveWindow(application) is not { } window || !window.DisplayGridlines)
        {
            return;
        }

        window.DisplayGridlines = false;
    }

    /// <summary>
    /// Adds the <c>tblGanttData</c> table over the header row, and returns it
    /// WITHOUT naming or presenting it.
    /// </summary>
    /// <param name="target">The Gantt worksheet.</param>
    /// <returns>The added table.</returns>
    /// <remarks>
    /// <para>
    /// Deliberately stops at the Add. Everything after it can throw, and the caller
    /// must be able to record the creation before any of it runs -- otherwise a
    /// refused rename leaves a real table on a sheet whose rollback promised no
    /// mutation, and the retry then finds a table the user never asked for.
    /// </para>
    /// <para>
    /// Splitting here is what makes the partial state <em>findable</em> as well:
    /// <see cref="RollBackDataTable(Worksheet, ListObject?)"/> takes the returned
    /// reference rather than searching by name, so a table whose rename never landed
    /// is still removed.
    /// </para>
    /// </remarks>
    private ListObject AddDataTable(Worksheet target)
    {
        int columnCount = GanttTableSchema.Default.Columns.Count;
        Excel.Range tableRange = GetHeaderRange(target, columnCount);
        ListObjects listObjects = target.ListObjects;
        return listObjects.Add(
            XlListObjectSourceType.xlSrcRange,
            tableRange,
            Type.Missing,
            XlYesNoGuess.xlYes,
            Type.Missing);
    }

    /// <summary>
    /// Names the table from the Core schema constant and applies the R2.7 appearance
    /// settings (no autofilter dropdowns, no banded rows) that keep the data panel
    /// visually neutral for the live Gantt (ADR-0007 D8).
    /// </summary>
    /// <param name="table">The added table.</param>
    private static void PresentDataTable(ListObject table)
    {
        table.Name = GanttTableSchema.TableName;
        table.ShowAutoFilter = false;
        table.ShowTableStyleRowStripes = false;
        table.ShowTableStyleColumnStripes = false;
    }

    /// <summary>
    /// The tolerance within which a measured gutter width counts as already correct.
    /// </summary>
    /// <remarks>
    /// Half a point: Excel stores a column width in characters and reports the width in
    /// points, so a round trip through one unit and back is not exact. Half a point is
    /// below what any border or grid line can show, so a column inside it needs no write
    /// and the workbook stays clean.
    /// </remarks>
    private const double _gutterWidthTolerancePt = 0.5;

    /// <summary>
    /// How many measured corrections the gutter width may take.
    /// </summary>
    /// <remarks>
    /// Two, because the characters-to-points relation is affine (a fixed cell padding
    /// plus a per-character advance) and one ratio therefore cannot land on the target.
    /// The second pass measures the width the first wrote and converges. A bound rather
    /// than "until it converges" keeps a host that never reports the width it was given
    /// from looping.
    /// </remarks>
    private const int _gutterCorrectionPasses = 2;

    /// <summary>
    /// Makes column A the chart's left margin by setting its width to the framing rows'
    /// padding height (ADR-0059, R5.18k).
    /// </summary>
    /// <param name="table">The Gantt data table, whose worksheet owns the gutter column.</param>
    /// <remarks>
    /// <para>
    /// <b>Two measured corrections, because the conversion is affine.</b> Excel expresses
    /// a column width in CHARACTERS of the Normal font and reports it in POINTS, and the
    /// relation is a fixed cell padding plus a per-character advance — not a ratio through
    /// the origin. One ratio therefore cannot land on the target, and with a first column
    /// near one character the residual is large: live report 2026-11-15 measured the
    /// gutter at 12pt after a single correction that aimed at 6pt. Each pass re-measures
    /// the width the previous pass wrote and corrects again; the second pass converges
    /// because the affine term is unchanged between them. The passes are BOUNDED rather
    /// than "until it converges", so a host that never reports the width it was given
    /// cannot loop.
    /// </para>
    /// <para>
    /// <b>The target is the chart's outer padding, not one of the padding rows.</b> The
    /// gutter is the frame's LEFT margin, so it reads the same token the frame's top,
    /// right and bottom margins read — <c>ChartOuterPaddingPt</c>, which ADR-0038 D4 keeps
    /// equal to the anchor row plus the bottom padding row. It used to read the bottom
    /// padding row alone, which left the left margin 0.25pt short before the affine
    /// residual made it 6pt short.
    /// </para>
    /// <para>
    /// <b>Zero writes on a correct sheet.</b> A column already at the target is not
    /// rewritten, for the same reason the date format and the hidden flags are not: a
    /// no-op pass must not mark the workbook dirty.
    /// </para>
    /// </remarks>
    private void ApplyLeadingGutterWidth(ListObject table)
    {
        if (table.Parent is not Worksheet worksheet
            || GetColumnRange(worksheet) is not { } column)
        {
            return;
        }

        double targetPt = LeadingGutterTargetPt;
        for (int pass = 0; pass < _gutterCorrectionPasses; pass++)
        {
            if (ReadColumnWidthCharacters(column) is not { } characters
                || characters <= 0
                || ReadColumnWidthPoints(column) is not { } points
                || points <= 0
                || CorrectedColumnWidthCharacters(characters, points, targetPt) is not { } corrected)
            {
                return;
            }

            SetColumnWidthCharacters(column, corrected);
        }
    }

    /// <summary>
    /// The width the leading gutter column must measure, in points: the chart's own
    /// outer padding, which is what the frame's other three margins measure.
    /// </summary>
    /// <remarks>
    /// One authority for the four margins. The value is the <c>ChartOuterPaddingPt</c>
    /// token rather than a literal, and rather than the bottom padding row's height alone,
    /// so the gutter and the frame cannot disagree about how much margin the chart has.
    /// </remarks>
    internal static double LeadingGutterTargetPt =>
        GanttCatalogues.MetricDefault("ChartOuterPaddingPt");

    /// <summary>
    /// Converts a column's current character width and measured point width into the
    /// character width that lands on <paramref name="targetPt"/>.
    /// </summary>
    /// <param name="characters">The width the column carries, in Excel's character unit.</param>
    /// <param name="points">That same width, as the host measured it, in points.</param>
    /// <param name="targetPt">The width the gutter needs, in points.</param>
    /// <returns>
    /// The character width to write, or <see langword="null"/> when nothing should be
    /// written.
    /// </returns>
    /// <remarks>
    /// <para>
    /// <b>Why this is a pure function.</b> The ratio between the two units belongs to the
    /// workbook's Normal font, so it must come from the sheet rather than a constant; the
    /// arithmetic that applies it is the part a test can pin without a host, and it is
    /// the part that would otherwise be wrong silently.
    /// </para>
    /// <para>
    /// A width already inside <see cref="_gutterWidthTolerancePt"/> returns
    /// <see langword="null"/> — the no-write path — and so does any input that is not a
    /// usable pair of positive, finite numbers: a correction computed from an unusable
    /// measurement would write a width nobody measured.
    /// </para>
    /// </remarks>
    internal static double? CorrectedColumnWidthCharacters(double characters, double points, double targetPt)
    {
        // One expression, so the three reasons for "no write" cannot drift apart: an
        // unusable pair, a target that is not a width, and a width already inside the
        // tolerance are all the same answer to the caller.
        bool usable = double.IsFinite(characters) && characters > 0
            && double.IsFinite(points) && points > 0
            && double.IsFinite(targetPt) && targetPt > 0;

        return usable && Math.Abs(points - targetPt) > _gutterWidthTolerancePt
            ? characters * targetPt / points
            : null;
    }

    /// <summary>
    /// Applies each column's <see cref="GanttColumnAccess"/> classification to the
    /// live table: engine columns are hidden and every non-authoring column's cells
    /// carry the locked format (R4.7C D1/D2, ADR-0029 D7/D8).
    /// </summary>
    /// <remarks>
    /// <para>
    /// This runs on Initialise only. The acceptance test "un-hiding one and
    /// refreshing restores it" is a <em>repair</em>, and repair on Refresh is
    /// R4.8A's orchestration; wiring it here would give this adapter a second
    /// trigger it does not own. What this row guarantees is that a freshly
    /// initialised workbook is correct, and that the classification driving it is
    /// the code-owned schema rather than a hand-written column list.
    /// </para>
    /// <para>
    /// <b>Hidden, not just locked.</b> A cell's <c>Locked</c> flag has no effect
    /// until the sheet is protected, and the add-in refuses a protected target
    /// rather than protecting one (ADR-0008 D4). So <c>Locked</c> alone would
    /// leave the engine columns fully visible on an ordinary sheet; hiding them
    /// is what actually presents the table the product describes.
    /// </para>
    /// <para>
    /// <b>Why the whole worksheet column is hidden.</b> Excel has no per-table
    /// hidden flag: a ListObject column is hidden by hiding the worksheet column
    /// behind it, which is what the Excel UI's own Hide command does. The
    /// alternative, zero column width, leaves a visible sliver and breaks
    /// print layout, so it is rejected.
    /// </para>
    /// </remarks>
    private void ApplyColumnPresentation(ListObject table)
    {
        ListColumns columns = GetTableColumns(table);
        IReadOnlyList<GanttTableColumn> schema = GanttTableSchema.Default.Columns;

        // The host's own table style is the BASE the theme's cell formatting sits on. A
        // hide/show re-applies it, so a neutral built-in style is what keeps the table's
        // lines stable when the user toggles a column (owner ruling 2026-11-14). Read
        // first: a table already carrying the style is not rewritten, so a converged
        // initialise still leaves the workbook clean.
        string? liveStyle = ReadTableStyleName(table);
        if (!string.Equals(liveStyle, GanttTableAppearance.TableStyleName, StringComparison.Ordinal))
        {
            SetTableStyle(table, GanttTableAppearance.TableStyleName);
        }

        // The theme's body font and vertical centring are the SAME for every column, so
        // they are written once over the table's whole columns rather than once per
        // column. Measured 2026-11-14 on the live host: the presentation pass cost
        // 252.3 ms for 17 columns (~15 ms each) and was 55% of Initialise, while the
        // columns' font and vertical alignment were being rewritten 17 times each with
        // an identical value. Two writes replace thirty-four.
        //
        // The whole column is still the target - not the table's body range - so a row
        // that does not exist yet already carries the theme instead of inheriting
        // whatever Excel decides when the user types.
        Excel.Range allColumns = GetEntireColumn(table.Range);
        ApplyBodyFont(allColumns);
        ApplyVerticalCentre(allColumns);

        for (int index = 1; index <= schema.Count; index++)
        {
            ListColumn column = GetColumnAt(columns, index);
            Excel.Range columnRange = column.Range;

            // The comparison looks at the BODY when the table has one, because the header
            // cell is locked separately after the loop (see below). Reading the whole list
            // column would report a MIXED range -- a locked header over an unlocked
            // authoring body -- as null, which the adapter treats as drift, so the write
            // would rerun on every Initialise and dirty the workbook for a sheet that is
            // already in the intended state.
            bool wantedLocked = schema[index - 1].IsLocked;
            Excel.Range? columnBody = column.DataBodyRange;
            bool? liveLocked = columnBody is null ? null : ReadLockedFlag(columnBody);
            if (liveLocked is not { } current || current != wantedLocked)
            {
                // The whole column, so a row that does not exist yet already carries the
                // class's own lock flag. The header cell is re-locked once below.
                columnRange.Locked = wantedLocked;
            }

            Excel.Range entireColumn = GetEntireColumn(columnRange);

            // `Range.Hidden` is declared `object` in this PIA (verified by reflection
            // over the installed Microsoft.Office.Interop.Excel 14.0.1), so comparing it
            // to a `bool` with `!=` boxed the right-hand side and compared references:
            // always true, whatever the host actually reported. Every column was
            // therefore rewritten on every Initialise, which marks the workbook dirty
            // for a sheet that is already in the intended state. The value is unwrapped
            // to a real `bool` first, so a column already carrying the schema's
            // visibility is left alone.
            bool wanted = schema[index - 1].IsHidden;
            if (ReadHiddenFlag(entireColumn) != wanted)
            {
                entireColumn.Hidden = wanted;
            }

            // A date column left on General shows its serial number, so the format is
            // part of the presentation contract, not an optional nicety.
            if (GanttTableSchema.IsDateColumn(schema[index - 1].Name))
            {
                ApplyDateColumnFormat(entireColumn);
            }

            // Only this column's alignment varies (R5.18d); the font and the vertical
            // centring are written once for the whole table above.
            ApplyHorizontalAlignment(entireColumn, GanttTableAppearance.AlignmentFor(schema[index - 1].Name));
        }

        // The visible columns take the owner-approved default width (R5.21 follow-up,
        // 2026-11-17). Applied after the classification pass so the engine columns,
        // which are now hidden, are skipped.
        ApplyVisibleColumnWidths(columns, schema);

        // The header row is locked for EVERY column (R5.18k follow-up). `ListColumn.Range`
        // includes the header cell, so the per-column write above left the headers of the
        // authoring columns unlocked -- and once the visible columns led the table, that
        // put an unlocked `Type` header directly above a protected body. A user could then
        // rename a schema column, which breaks the name-keyed column map every adapter
        // builds. Written only when the host does not already report it locked, so a
        // refresh does not dirty the workbook.
        Excel.Range? headerRow = table.HeaderRowRange;
        if (headerRow is not null && headerRow.Locked is not true)
        {
            headerRow.Locked = true;
        }

        // Table-wide, so they run once rather than per column.
        ApplyHeaderFormat(table);
        ApplyBorderColour(table);
    }

    /// <summary>
    /// Sets every user-visible column to
    /// <see cref="GanttTableAppearance.DefaultVisibleColumnWidthPt"/>, read-before-write
    /// and bounded at two measured corrections.
    /// </summary>
    /// <param name="columns">The live table's columns.</param>
    /// <param name="schema">The schema, in the table's column order.</param>
    /// <remarks>
    /// <para>
    /// Excel expresses a column width in characters and reports it in points, and the
    /// relation is affine, so one correction cannot land exactly on a point target. The
    /// same two-pass bound the gutter uses is applied here, and a column already inside
    /// the tolerance is left alone so a converged Initialise writes nothing.
    /// </para>
    /// <para>
    /// Engine columns are skipped: their visibility is the schema's and they carry zero
    /// width, so writing a width into one would either fail or store a value nobody sees.
    /// </para>
    /// </remarks>
    internal virtual void ApplyVisibleColumnWidths(
        ListColumns columns,
        IReadOnlyList<GanttTableColumn> schema)
    {
        double targetPt = GanttTableAppearance.DefaultVisibleColumnWidthPt;
        for (int index = 1; index <= schema.Count; index++)
        {
            if (schema[index - 1].IsHidden)
            {
                continue;
            }

            ListColumn column = GetColumnAt(columns, index);
            Excel.Range entireColumn = GetEntireColumn(column.Range);
            for (int pass = 0; pass < _gutterCorrectionPasses; pass++)
            {
                if (ReadColumnWidthCharacters(entireColumn) is not { } characters
                    || ReadColumnWidthPoints(entireColumn) is not { } points
                    || CorrectedColumnWidthCharacters(characters, points, targetPt) is not { } corrected)
                {
                    break;
                }

                SetColumnWidthCharacters(entireColumn, corrected);
            }
        }
    }

    /// <summary>Applies the theme's header fill, text colour and header type to the table's header row.</summary>
    /// <param name="table">The visible data table.</param>
    /// <remarks>
    /// <para>
    /// The header's fill, type and text colour are the chart theme's; Excel's table style
    /// keeps every border it draws inside the table (owner ruling 2026-11-13). Both proxies
    /// are held locally rather than chained.
    /// </para>
    /// <para>
    /// <b>The text colour is not optional.</b> Live evidence 2026-11-14: writing the white
    /// <see cref="GanttTableAppearance.HeaderFill"/> without it left the table style's white
    /// header font in place, so every schema name was present and invisible. The fill and
    /// the text colour are written together, from the same authority.
    /// </para>
    /// </remarks>
    internal virtual void ApplyHeaderFormat(ListObject table)
    {
        Excel.Range header = table.HeaderRowRange;
        Font font = header.Font;
        ApplyHeaderType(font);
        font.Color = GanttTableAppearance.HeaderTextColour.ARGB;
        Interior interior = header.Interior;
        interior.Color = GanttTableAppearance.HeaderFill.ARGB;
    }

    /// <summary>Writes the theme's header type onto a header row's font.</summary>
    /// <param name="font">The header row's font.</param>
    /// <remarks>
    /// The bold flag is written rather than left alone. Excel's table style bolds a header
    /// row, so a regular header only exists if the adapter says so — and the ruling
    /// (2026-11-14) is that the header matches the chart's period band, which is regular.
    /// One seam, so the initialiser and the recovery cannot disagree about its type.
    /// </remarks>
    internal virtual void ApplyHeaderType(Font font)
    {
        font.Name = GanttTableAppearance.FontFamily;
        font.Size = GanttTableAppearance.HeaderFontSizePt;
        font.Bold = GanttTableAppearance.HeaderIsBold;
    }

    /// <summary>
    /// Recolours every border of the table and gives its outside edge the frame's weight.
    /// </summary>
    /// <param name="table">The visible data table.</param>
    /// <remarks>
    /// <c>Borders.Color</c> writes the colour of every border the range contains and leaves
    /// each border's line style and weight alone, which is the split the 2026-11-13 ruling
    /// describes: the table style owns the cell grid, the theme owns the colour. The
    /// 2026-11-14 ruling adds one exception — the table's <em>outside</em> edge takes the
    /// chart frame's weight, so the two boundaries meet at the same 1pt instead of one
    /// stepping down to the other. Only the four edge indices are written; the interior
    /// lines keep whatever weight the table style gives them.
    /// </remarks>
    internal virtual void ApplyBorderColour(ListObject table)
    {
        Excel.Range range = table.Range;
        Borders borders = range.Borders;
        borders.Color = GanttTableAppearance.BorderColour.ARGB;
        foreach (XlBordersIndex edge in _outsideBorderEdges)
        {
            // Excel's cell-border weights are a closed set, not a point width: xlThin is
            // the 1pt weight, which is the frame token's default (MajorBoundaryPt).
            SetBorderWeight(borders, edge, XlBorderWeight.xlThin);
        }
    }

    /// <summary>Writes one border's weight.</summary>
    /// <param name="borders">The table range's border collection.</param>
    /// <param name="edge">Which border to write.</param>
    /// <param name="weight">The weight to write.</param>
    /// <remarks>
    /// <c>Borders.Item</c> is an indexed COM property, so it is a documented seam like
    /// <see cref="GetTableAt"/>: expression trees cannot contain it (CS0855) and the
    /// contract tests substitute this member. The one proxy is held in a local rather than
    /// chained, per the COM ownership rule.
    /// </remarks>
    internal virtual void SetBorderWeight(Borders borders, XlBordersIndex edge, XlBorderWeight weight)
    {
        Border border = borders[edge];
        border.Weight = weight;
    }

    /// <summary>Reads the table's own Excel table-style name.</summary>
    /// <param name="table">The visible data table.</param>
    /// <returns>The style's name, or <see langword="null"/> when the host reports none.</returns>
    /// <remarks>
    /// <c>ListObject.TableStyle</c> is <c>object</c>-typed and reports either a
    /// <c>TableStyle</c> proxy or the name it was assigned by. The proxy's <c>Name</c> is
    /// read through a local rather than chained, per the COM ownership rule; the
    /// comparison itself lives at the call site so this stays a seam.
    /// </remarks>
    internal virtual string? ReadTableStyleName(ListObject table)
    {
        object style = table.TableStyle;
        return style switch
        {
            TableStyle named => named.Name,
            string text => text,
            _ => null,
        };
    }

    /// <summary>Assigns a built-in table style by name.</summary>
    /// <param name="table">The visible data table.</param>
    /// <param name="styleName">The built-in style's name.</param>
    internal virtual void SetTableStyle(ListObject table, string styleName) =>
        table.TableStyle = styleName;

    /// <summary>Applies the theme's body font family and size to a whole worksheet column.</summary>
    /// <param name="entireColumn">The worksheet column behind the table column.</param>
    /// <remarks>
    /// One proxy is held locally rather than chained through <c>range.Font.Name</c>: the COM
    /// rule in ADR-0011 is that no proxy expression is chained, and a chained set here would
    /// also leak an un-released <c>Font</c> proxy on every column of every initialise.
    /// </remarks>
    internal virtual void ApplyBodyFont(Excel.Range entireColumn)
    {
        Font font = entireColumn.Font;
        font.Name = GanttTableAppearance.FontFamily;
        font.Size = GanttTableAppearance.BodyFontSizePt;
    }

    /// <summary>Middle-aligns a whole worksheet column.</summary>
    /// <param name="entireColumn">The worksheet column behind the table column.</param>
    /// <remarks>
    /// A table row is one worksheet row, so a top-aligned cell sits against the row above as
    /// soon as that row grows — which is exactly what the row-height normaliser does on a
    /// group expand. Middle is therefore the only alignment that stays correct.
    /// </remarks>
    internal virtual void ApplyVerticalCentre(Excel.Range entireColumn) =>
        entireColumn.VerticalAlignment = XlVAlign.xlVAlignCenter;

    /// <summary>Applies the column's horizontal alignment to a whole worksheet column.</summary>
    /// <param name="entireColumn">The worksheet column behind the table column.</param>
    /// <param name="alignment">The column's alignment, from the Core appearance authority.</param>
    internal virtual void ApplyHorizontalAlignment(Excel.Range entireColumn, GanttCellAlignment alignment) =>
        entireColumn.HorizontalAlignment = alignment == GanttCellAlignment.Centre
            ? XlHAlign.xlHAlignCenter
            : XlHAlign.xlHAlignLeft;

    /// <summary>
    /// Reads <c>Range.Hidden</c> as a <see cref="bool"/>.
    /// </summary>
    /// <param name="range">The worksheet column behind a table column.</param>
    /// <returns>
    /// The column's hidden state. A value the host does not report as a boolean reads
    /// as <see langword="false"/>, which matches the ordinary visible-column default
    /// and therefore causes the write that makes the state correct.
    /// </returns>
    /// <remarks>
    /// The PIA types <c>Hidden</c> as <see cref="object"/>, so the value arrives boxed
    /// and must be unwrapped before any comparison. An unrecognised or absent value
    /// falls back to "not hidden" rather than being propagated: a column whose real
    /// state is unknown is written, and a write is the safe direction because it makes
    /// the column match the schema instead of leaving a possibly-wrong state alone.
    /// </remarks>
    private static bool ReadHiddenFlag(Excel.Range range) => range.Hidden switch
    {
        bool flag => flag,
        null => false,
        _ => bool.TryParse(
            Convert.ToString(range.Hidden, CultureInfo.InvariantCulture),
            out bool parsed) && parsed,
    };

    /// <summary>
    /// Reads <c>Range.Locked</c>.
    /// </summary>
    /// <param name="range">The range to read.</param>
    /// <returns>
    /// The flag, or <see langword="null"/> when the host reports a mixed range (a locked
    /// header over an unlocked body) or a value that is not a boolean.
    /// </returns>
    /// <remarks>
    /// <c>Locked</c> is declared <see cref="object"/> in this PIA too, so it is unboxed
    /// before comparison for the same reason <c>Hidden</c> is. <see langword="null"/>
    /// deliberately differs from BOTH desired states: a mixed range is drift, and treating
    /// it as "already correct" would report success over a range the adapter never fixed.
    /// </remarks>
    private static bool? ReadLockedFlag(Excel.Range range) => range.Locked switch
    {
        bool flag => flag,
        null => null,
        _ => bool.TryParse(
            Convert.ToString(range.Locked, CultureInfo.InvariantCulture),
            out bool parsed)
            ? parsed
            : null,
    };

    /// <summary>
    /// Writes the date format onto a date column's whole worksheet column, unless it
    /// already carries it.
    /// </summary>
    /// <param name="entireColumn">The worksheet column behind the table column.</param>
    /// <remarks>
    /// <para>
    /// The WHOLE column, not the table's body. A date typed into an empty cell, and a
    /// date written into a row that does not exist yet, both need the format already
    /// in place; formatting only the body leaves every future row on General, which is
    /// exactly how a date reached the sheet as its serial number.
    /// </para>
    /// <para>
    /// The read-before-write is the same discipline the hidden flag follows: rewriting
    /// an unchanged format marks the workbook dirty for a sheet that is already in the
    /// intended state. <c>NumberFormat</c> is <see cref="object"/>-typed in this PIA, so
    /// a value that is not a string reads as "not the wanted format" and is written.
    /// </para>
    /// <para>
    /// The pattern comes from the single Core authority
    /// (<see cref="GanttDateFormatting.WorksheetPatternFor"/>) and is
    /// <see cref="GanttDateDisplayFormat.DdMMMyy"/>, <c>dd-mmm-yy</c>, which is what the
    /// column is styled with (owner ruling 2026-11-14). It was <c>dd/mm/yyyy</c>: the
    /// adapter hardcoded the other approved member, so the columns were styled with a
    /// pattern nobody had chosen. A workbook whose stored setting names another member is
    /// the settings-driven presentation pass, not a second spelling of the pattern here.
    /// </para>
    /// </remarks>
    private void ApplyDateColumnFormat(Excel.Range entireColumn)
    {
        string pattern = GanttDateFormatting.WorksheetPatternFor(GanttDateDisplayFormat.DdMMMyy);
        if (string.Equals(ReadNumberFormat(entireColumn), pattern, StringComparison.Ordinal))
        {
            return;
        }

        SetNumberFormat(entireColumn, pattern);
    }

    /// <summary>
    /// Writes the table title into the reserved row above the header
    /// (ADR-0030 D4/D6, R4.7I slice 1).
    /// </summary>
    /// <remarks>
    /// <para>
    /// <b>The title is a cell value, not a drawn shape.</b> It is editable, printable,
    /// and survives save/reopen without a shape. <c>SceneBuilder</c> emits no title
    /// primitive under the <c>LiveExcel</c> profile (D6); the export profile still
    /// emits one.
    /// </para>
    /// <para>
    /// <b>No row is structurally inserted.</b> The adopt path only runs on a pristine
    /// sheet, so row 1 is already empty and writing into it produces exactly the
    /// reserved layout the plan's Option A diagram shows. That is strictly safer than
    /// <c>Rows(1).Insert</c>: there is no structural mutation to roll back, so no
    /// refusal path can leave a stray row and a shifted table behind it. The header
    /// range then starts at row 2 and the table is created from it.
    /// </para>
    /// <para>
    /// The value comes from the stored <c>ChartTitle</c> setting rather than a local
    /// literal, so the cell and the export composition cannot name different charts.
    /// </para>
    /// </remarks>
    private static void WritePlotAnchorName(Worksheet target)
    {
        Names names = target.Names;
        _ = names.Add(
            GanttWorkbookContract.PlotAnchorDefinedName,
            GanttSheetLayout.BuildPlotAnchorRefersTo(target.Name));
    }

}
