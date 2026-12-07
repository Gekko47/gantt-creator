using GanttCreator.Core;

namespace GanttCreator.AddIn;

internal sealed partial class ThemeSettingsForm : Form
{
    private void CreateCustomStylesTab()
    {
#pragma warning disable CA1303 // Literal strings are UI labels in a WinForms dialog; localization is out of scope for R5.6a.
        TabPage tab = new TabPage("Custom styles")
        {
            Padding = new Padding(8),
        };
        _tabControl.TabPages.Add(tab);

        // The master-detail shape the Entity styles tab uses, so the two read
        // as one dialog: the list of user-created styles on the left, the
        // selected style's properties on the right.
        //
        // Every position comes from a layout container, not from a hard-coded
        // coordinate. The previous revision placed the controls absolutely
        // inside a scrolling panel, so the New button overlapped the key box,
        // the permitted-label list ran past its group, the Delete button was
        // clipped, and the content was wider than the tab, which produced a
        // horizontal scroll bar.
        SplitContainer split = new SplitContainer
        {
            Dock = DockStyle.Fill,
            Orientation = Orientation.Vertical,

            // See CreateColoursTab: SplitterDistance cannot be assigned here
            // (the split is still 150px wide, so 240 clamps to 121 and
            // FixedPanel keeps it there). This only floors the user's drag;
            // PlaceMasterColumn is what opens the column for the list and the
            // New row at the bottom of it.
            Panel1MinSize = 240,
            FixedPanel = FixedPanel.Panel1,
        };
        tab.Controls.Add(split);
        PlaceMasterColumn(split, 240);

        // --- The master: the list of user-created styles. ---
        Panel master = new Panel
        {
            Dock = DockStyle.Fill,
            Padding = new Padding(0, 0, 8, 0),
        };
        split.Panel1.Controls.Add(master);

        _customStyleListGroup.Dock = DockStyle.Fill;
        _customStyleListGroup.Text = "Custom styles";
        _customStyleListGroup.Padding = new Padding(8, 4, 8, 4);

        TableLayoutPanel listLayout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 3,
        };
        _ = listLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        _ = listLayout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        _ = listLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
        _ = listLayout.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        _customStyleListLabel.AutoSize = true;
        listLayout.Controls.Add(_customStyleListLabel, 0, 0);

        _customStyleList.Dock = DockStyle.Fill;
        _customStyleList.IntegralHeight = false;
        _customStyleList.SelectedIndexChanged += CustomStyleList_SelectedIndexChanged;
        listLayout.Controls.Add(_customStyleList, 0, 1);

        // The empty-state hint sits under the list and wraps to the column
        // width, so the instruction is never clipped.
        _customStyleListHint.AutoSize = true;
        _customStyleListHint.MaximumSize = new Size(200, 0);
        listLayout.Controls.Add(_customStyleListHint, 0, 2);

        _customStyleListGroup.Controls.Add(listLayout);
        master.Controls.Add(_customStyleListGroup);

        // The New-style row. The key box and the button sit in a two-column
        // table: the key box is the flexible column and the button owns an
        // autosized one, so the button can never be pushed past the master
        // column's edge. A FlowLayoutPanel could not make that guarantee — it
        // laid the button out at x=138 and clipped it at the column's 113px.
        TableLayoutPanel newRow = new TableLayoutPanel
        {
            Dock = DockStyle.Bottom,
            ColumnCount = 2,
            RowCount = 1,
            AutoSize = true,
            Padding = new Padding(0, 8, 0, 0),
        };
        _ = newRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        _ = newRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        _ = newRow.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        // Anchored rather than docked: a Docked child measures as empty to an
        // AutoSize row (the same collapse the property groups hit), whereas the
        // anchor stretches the box across its cell while still reporting its
        // own 22px height for the row to grow around.
        _customNewKeyText.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
        _customNewKeyText.Margin = new Padding(0, 0, 8, 0);
        newRow.Controls.Add(_customNewKeyText, 0, 0);
        _customNewButton.Click += CustomNewButton_Click;
        _customNewButton.Margin = new Padding(0);
        newRow.Controls.Add(_customNewButton, 1, 0);
        master.Controls.Add(newRow);

        // --- The detail: the selected style's properties. ---
        _customStyleEditGroup.Dock = DockStyle.Fill;
        _customStyleEditGroup.Text = "Edit selected style";
        _customStyleEditGroup.Padding = new Padding(8);
        split.Panel2.Controls.Add(_customStyleEditGroup);

        // The property groups are stacked in a table rather than a flow panel:
        // a flow panel gives every child its own preferred width, so the groups
        // were 420px wide inside a 616px panel and left a wide empty strip on
        // the right. A table's single percent-width column gives every group
        // the panel's full width, and each group still hugs its own content.
        //
        // The table is two rows: the properties scroll, and the Delete row is
        // pinned below them so it can never be pushed out of sight by the
        // groups above it.
        TableLayoutPanel detail = new()
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 2,
        };
        _ = detail.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        _ = detail.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
        _ = detail.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        _customStyleEditGroup.Controls.Add(detail);

        TableLayoutPanel properties = new()
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 5,
            AutoScroll = true,
        };
        _ = properties.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        for (int row = 0; row < 5; row++)
        {
            _ = properties.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        }

        // The style key, read-only: it names the row, and a rename is a
        // delete plus a create, so the key is not edited in place.
        TableLayoutPanel keyRow = NewPropertyTable();
        keyRow.Dock = DockStyle.Top;
        _customStyleKeyText.ReadOnly = true;
        AddPropertyRow(keyRow, _customStyleKeyLabel, _customStyleKeyText, 0);
        properties.Controls.Add(keyRow, 0, 0);

        // The property groups, one per concern: Fill, Outline, Label, Size.
        TableLayoutPanel fillTable = NewPropertyTable();
        AddCustomColourRow(fillTable, "Colour", _customStyleFillText, _customFillColorButton, _customFillSwatch, 0, CustomFillColorButton_Click);
        AddCustomPropertyRow(fillTable, "Pattern", _customHatchPatternCombo, 1);
        AddCustomColourRow(fillTable, "Background", _customStyleBackgroundText, _customBackgroundColorButton, _customBackgroundSwatch, 2, CustomBackgroundColorButton_Click);
        GroupBox fillGroup = NewPropertyGroup("Fill");
        fillGroup.Controls.Add(fillTable);
        properties.Controls.Add(fillGroup, 0, 1);

        TableLayoutPanel outlineTable = NewPropertyTable();
        AddCustomColourRow(outlineTable, "Colour", _customStyleStrokeText, _customStrokeColorButton, _customStrokeSwatch, 0, CustomStrokeColorButton_Click);
        AddCustomPropertyRow(outlineTable, "Width", _customOutlineWidthNumeric, 1);
        AddCustomPropertyRow(outlineTable, "Line style", _customStrokeDashCombo, 2);
        GroupBox outlineGroup = NewPropertyGroup("Outline");
        outlineGroup.Controls.Add(outlineTable);
        properties.Controls.Add(outlineGroup, 0, 2);

        TableLayoutPanel labelTable = NewPropertyTable();
        AddCustomColourRow(labelTable, "Colour", _customStyleTextText, _customTextColorButton, _customTextSwatch, 0, CustomTextColorButton_Click);
        AddCustomPropertyRow(labelTable, "Default", _customDefaultLabelCombo, 1);
        AddCustomPropertyRow(labelTable, "Allowed", _customAllowedLabelList, 2);
        GroupBox labelGroup = NewPropertyGroup("Label");
        labelGroup.Controls.Add(labelTable);
        properties.Controls.Add(labelGroup, 0, 3);

        TableLayoutPanel sizeTable = NewPropertyTable();
        AddCustomPropertyRow(sizeTable, "Bar height", _customActivityHeightNumeric, 0);
        AddCustomPropertyRow(sizeTable, "Milestone size", _customMilestoneSizeNumeric, 1);
        _customMilestoneSizeNumeric.Minimum = 0;
        _customMilestoneSizeNumeric.AccessibleDescription =
            "Zero uses the chart's milestone size.";
        _customActivityHeightNumeric.AccessibleDescription =
            "Zero uses the height this entity kind's own style carries.";
        GroupBox sizeGroup = NewPropertyGroup("Size");
        sizeGroup.Controls.Add(sizeTable);
        properties.Controls.Add(sizeGroup, 0, 4);

        detail.Controls.Add(properties, 0, 0);

        // Delete only applies to a selected style, so it gets its own row at
        // the foot of the property panel rather than sitting over a group.
        FlowLayoutPanel deleteRow = new FlowLayoutPanel
        {
            Dock = DockStyle.Top,
            FlowDirection = FlowDirection.LeftToRight,
            AutoSize = true,
            WrapContents = false,
            Margin = new Padding(0),
        };
        _customDeleteButton.Click += CustomDeleteButton_Click;
        _customDeleteButton.Margin = new Padding(0);
        deleteRow.Controls.Add(_customDeleteButton);
        detail.Controls.Add(deleteRow, 0, 1);

        // The rename sits on its own row above Delete: the key names the
        // style, so it is not edited in place, and the new key is typed into
        // its own field rather than into the read-only key display.
        FlowLayoutPanel renameRow = new FlowLayoutPanel
        {
            Dock = DockStyle.Top,
            FlowDirection = FlowDirection.LeftToRight,
            AutoSize = true,
            WrapContents = false,
            Margin = new Padding(0),
        };
        Label renameLabel = new()
        {
            Text = "Rename to",
            AutoSize = true,
            Margin = new Padding(0, 4, 6, 0),
        };
        _customRenameKeyText.Margin = new Padding(0, 2, 6, 0);
        _customRenameKeyText.AccessibleDescription =
            "The new key for the selected custom style. Leave empty for no rename.";
        _customRenameButton.Click += CustomRenameButton_Click;
        _customRenameButton.Margin = new Padding(0);
        renameRow.Controls.Add(renameLabel);
        renameRow.Controls.Add(_customRenameKeyText);
        renameRow.Controls.Add(_customRenameButton);
        detail.Controls.Add(renameRow, 0, 2);

        PopulateCustomStyleVocabularies();

        // The permitted-label list's window is font-relative rather than a
        // fixed pixel height, so it always shows the same whole number of
        // positions and never a sliver of a twelfth. It is sized to hold every
        // position in the vocabulary, so the list never has to be scrolled to
        // reach a position. With IntegralHeight on, the control snaps the
        // requested height down to whole items.
        _customAllowedLabelList.Height =
            (_customAllowedLabelList.ItemHeight * _customAllowedLabelList.Items.Count) + 6;

        UpdateCustomStyleListHint();
#pragma warning restore CA1303
    }

    /// <summary>
    /// Adds a labelled colour row (hex text box, picker button, swatch) to a
    /// property group's table.
    /// </summary>
    /// <param name="table">The group's property table.</param>
    /// <param name="label">The property label.</param>
    /// <param name="textBox">The hex text box.</param>
    /// <param name="pickerButton">The colour picker button.</param>
    /// <param name="swatch">The colour swatch.</param>
    /// <param name="row">The row the control sits in.</param>
    /// <param name="pickerClick">The click handler for this row's picker button.</param>
    private void AddCustomColourRow(
        TableLayoutPanel table,
        string label,
        TextBox textBox,
        Button pickerButton,
        Panel swatch,
        int row,
        EventHandler pickerClick)
    {
        textBox.TextChanged += CustomStyleColourTextChanged;
        pickerButton.Click += pickerClick;

        // The three colour controls travel together in one right-anchored
        // cluster, so the swatch can never drift away from the colour it
        // shows — which is what made the swatch look like it belonged to a
        // different property.
        AddClusterRow(table, label, row, textBox, pickerButton, swatch);
    }

    /// <summary>
    /// Adds a labelled row holding a single property control.
    /// </summary>
    /// <param name="table">The group's property table.</param>
    /// <param name="label">The property label.</param>
    /// <param name="control">The property control.</param>
    /// <param name="row">The row the control sits in.</param>
    private static void AddCustomPropertyRow(
        TableLayoutPanel table,
        string label,
        Control control,
        int row) => AddPropertyRow(table, label, control, row);

    /// <summary>
    /// Populates the closed vocabularies the custom-style editor offers: the
    /// fill patterns and the label positions. They are code-owned, so they are
    /// listed once rather than edited.
    /// </summary>
    private void PopulateCustomStyleVocabularies()
    {
        foreach (GanttHatchPattern pattern in Enum.GetValues<GanttHatchPattern>())
        {
            _ = _customHatchPatternCombo.Items.Add(new HatchPatternItem(pattern, DescribeHatchPattern(pattern)));
        }

        foreach (GanttLabelPosition position in Enum.GetValues<GanttLabelPosition>())
        {
            _ = _customAllowedLabelList.Items.Add(new LabelPositionItem(position, DescribeLabelPosition(position)));
        }

        // The default-position combo is NOT populated here: it offers exactly
        // the positions the style PERMITS, so it is rebuilt from the checked
        // items of the permitted-label list (R5.6d WI-C). The writer's rule
        // is that the default must be one of the permitted positions, so a
        // combo that offered every position would let the user choose a pair
        // the workbook cannot store.
        _ = _customDefaultLabelCombo.Items.Add(
            new LabelPositionItem(GanttLabelPosition.Auto, DescribeLabelPosition(GanttLabelPosition.Auto)));

        foreach (GanttStrokeDash dash in Enum.GetValues<GanttStrokeDash>())
        {
            _ = _customStrokeDashCombo.Items.Add(new StrokeDashItem(dash, DescribeStrokeDash(dash)));
        }

        _customHatchPatternCombo.SelectedIndexChanged += CustomStylePropertyChanged;
        _customDefaultLabelCombo.SelectedIndexChanged += CustomStylePropertyChanged;
        _customStrokeDashCombo.SelectedIndexChanged += CustomStylePropertyChanged;
        _customOutlineWidthNumeric.ValueChanged += CustomStylePropertyChanged;
        _customActivityHeightNumeric.ValueChanged += CustomStylePropertyChanged;
        _customMilestoneSizeNumeric.ValueChanged += CustomStylePropertyChanged;
        _customAllowedLabelList.ItemCheck += CustomStyleAllowedLabelItemCheck;

        // The size controls are bounded by the same catalogue tokens the
        // global metric controls use, so a custom style cannot carry a size
        // the entity guide forbids and the control can refuse the value
        // rather than the writer.
        ApplyMetricRange(_customOutlineWidthNumeric, "StandardOutlinePt");
        ApplyMetricRange(_customActivityHeightNumeric, "ActivityHeightPt");
        ApplyMetricRange(_customMilestoneSizeNumeric, "MilestoneSizePt");
    }

    /// <summary>
    /// Bounds a numeric control by its catalogue metric token's range. The
    /// minimum is zero rather than the token's minimum, because zero is the
    /// style contract's "not applicable to this entity kind" value: a style
    /// used by an activity carries a zero milestone size and vice versa.
    /// </summary>
    /// <param name="numeric">The control to bound.</param>
    /// <param name="tokenName">The catalogue metric token name.</param>
    private static void ApplyMetricRange(NumericUpDown numeric, string tokenName)
    {
        GanttMetricToken? token = GanttCatalogues.Metrics
            .FirstOrDefault(candidate => string.Equals(candidate.Name, tokenName, StringComparison.Ordinal));
        if (token is null)
        {
            return;
        }

        numeric.Minimum = 0m;
        numeric.Maximum = (decimal)token.Maximum;
    }

    /// <summary>
    /// A hatch pattern paired with its user-facing label.
    /// </summary>
    /// <param name="Pattern">The pattern value.</param>
    /// <param name="Label">The display name.</param>
    private sealed record HatchPatternItem(GanttHatchPattern Pattern, string Label)
    {
        /// <inheritdoc />
        public override string ToString() => Label;
    }

    /// <summary>
    /// A label position paired with its user-facing label.
    /// </summary>
    /// <param name="Position">The position value.</param>
    /// <param name="Label">The display name.</param>
    internal sealed record LabelPositionItem(GanttLabelPosition Position, string Label)
    {
        /// <inheritdoc />
        public override string ToString() => Label;
    }

    /// <summary>
    /// A stroke dash pattern paired with its user-facing label.
    /// </summary>
    /// <param name="Dash">The dash value.</param>
    /// <param name="Label">The display name.</param>
    private sealed record StrokeDashItem(GanttStrokeDash Dash, string Label)
    {
        /// <inheritdoc />
        public override string ToString() => Label;
    }

    /// <summary>
    /// Returns the user-facing name of a stroke dash pattern.
    /// </summary>
    /// <param name="dash">The dash pattern.</param>
    /// <returns>The display name.</returns>
    private static string DescribeStrokeDash(GanttStrokeDash dash) => dash switch
    {
        GanttStrokeDash.Solid => "Solid",
        GanttStrokeDash.SquareDot => "Square dot",
        GanttStrokeDash.RoundDot => "Round dot",
        GanttStrokeDash.Dash => "Dash",
        GanttStrokeDash.DashDot => "Dash dot",
        GanttStrokeDash.LongDash => "Long dash",
        _ => dash.ToString(),
    };

    /// <summary>
    /// Returns the user-facing name of a fill pattern.
    /// </summary>
    /// <param name="pattern">The pattern.</param>
    /// <returns>The display name.</returns>
    private static string DescribeHatchPattern(GanttHatchPattern pattern) => pattern switch
    {
        GanttHatchPattern.None => "Solid",
        GanttHatchPattern.ForwardDiagonal => "Forward diagonal",
        GanttHatchPattern.BackwardDiagonal => "Backward diagonal",
        GanttHatchPattern.Cross => "Cross",
        _ => pattern.ToString(),
    };

    /// <summary>
    /// Returns the user-facing name of a label position.
    /// </summary>
    /// <param name="position">The position.</param>
    /// <returns>The display name.</returns>
    private static string DescribeLabelPosition(GanttLabelPosition position) => position switch
    {
        GanttLabelPosition.None => "None",
        GanttLabelPosition.Auto => "Automatic",
        GanttLabelPosition.Left => "Left",
        GanttLabelPosition.Right => "Right",
        GanttLabelPosition.Inside => "Inside",
        GanttLabelPosition.TopLeft => "Top left",
        GanttLabelPosition.TopRight => "Top right",
        GanttLabelPosition.BottomLeft => "Bottom left",
        GanttLabelPosition.BottomRight => "Bottom right",
        GanttLabelPosition.DataPanelLeft => "Data panel",
        GanttLabelPosition.PlotCentre => "Plot centre",
        GanttLabelPosition.Both => "Both",
        _ => position.ToString(),
    };

    private void CustomStyleList_SelectedIndexChanged(object? sender, EventArgs e)
    {
        _selectedCustomStyleKey = _customStyleList.SelectedItem as string;
        bool hasSelection = _selectedCustomStyleKey is not null;
        _customDeleteButton.Enabled = hasSelection;
        _customRenameButton.Enabled = hasSelection;
        _customRenameKeyText.Enabled = hasSelection;
        _customStyleEditGroup.Enabled = hasSelection;

        if (hasSelection && _selectedCustomStyleKey is { } key &&
            _customStyleEdits.TryGetValue(key, out CustomStyleState? state))
        {
            LoadCustomStyleIntoEditor(state);
        }
        else
        {
            ClearCustomStyleEditor();
        }

        UpdateCustomStyleListHint();
    }

    /// <summary>
    /// Loads a style's full property state into the editor controls. The
    /// controls are written directly rather than through their change events,
    /// so populating the editor does not itself mark the style as edited.
    /// </summary>
    /// <param name="state">The style state to load.</param>
    private void LoadCustomStyleIntoEditor(CustomStyleState state)
    {
        _suppressCustomStyleSync = true;
        try
        {
            LoadCustomStyleIntoEditorCore(state);
        }
        finally
        {
            _suppressCustomStyleSync = false;
        }
    }

    /// <summary>
    /// Writes a style's property state into the editor controls.
    /// </summary>
    /// <param name="state">The style state to load.</param>
    private void LoadCustomStyleIntoEditorCore(CustomStyleState state)
    {
        _customStyleKeyText.Text = _selectedCustomStyleKey ?? string.Empty;
        _customStyleFillText.Text = state.Fill;
        _customStyleStrokeText.Text = state.Stroke;
        _customStyleTextText.Text = state.Text;
        _customStyleBackgroundText.Text = state.HatchBackground;
        _customFillSwatch.BackColor = ParseColourOrDefault(state.Fill);
        _customStrokeSwatch.BackColor = ParseColourOrDefault(state.Stroke);
        _customTextSwatch.BackColor = ParseColourOrDefault(state.Text);
        _customBackgroundSwatch.BackColor = ParseColourOrDefault(state.HatchBackground);

        _customHatchPatternCombo.SelectedItem =
            _customHatchPatternCombo.Items.Cast<HatchPatternItem>()
                .FirstOrDefault(item => item.Pattern == state.HatchPattern);
        _customStrokeDashCombo.SelectedItem =
            _customStrokeDashCombo.Items.Cast<StrokeDashItem>()
                .FirstOrDefault(item => item.Dash == state.StrokeDash);

        // The background is enabled by the style's pattern, so it is resolved
        // from the pattern the editor has just loaded (ADR-0077).
        SyncCustomBackgroundEnabled();

        for (int index = 0; index < _customAllowedLabelList.Items.Count; index++)
        {
            bool isChecked = _customAllowedLabelList.Items[index] is LabelPositionItem item
                && state.AllowedLabelPositions.Contains(item.Position);
            _customAllowedLabelList.SetItemChecked(index, isChecked);
        }

        // The default combo offers exactly the permitted positions, so it is
        // rebuilt from the list before the stored default is selected (R5.6d
        // WI-C). A stored default that the style does not permit falls back
        // to a permitted one, because the workbook cannot store the pair.
        RebuildDefaultLabelCombo(CheckedAllowedLabelPositions());
        _customDefaultLabelCombo.SelectedItem =
            _customDefaultLabelCombo.Items.Cast<LabelPositionItem>()
                .FirstOrDefault(item => item.Position == state.DefaultLabelPosition);

        _customOutlineWidthNumeric.Value = ClampToNumericRange(state.StandardOutlinePt, _customOutlineWidthNumeric);
        _customActivityHeightNumeric.Value = ClampToNumericRange(state.ActivityHeightPt, _customActivityHeightNumeric);
        _customMilestoneSizeNumeric.Value = ClampToNumericRange(state.MilestoneSizePt, _customMilestoneSizeNumeric);
    }

    /// <summary>
    /// Clamps a stored value into a numeric control's range, so a stored
    /// value outside the control's bounds cannot throw on assignment.
    /// </summary>
    /// <param name="value">The stored value.</param>
    /// <param name="numeric">The target control.</param>
    /// <returns>The clamped value.</returns>
    private static decimal ClampToNumericRange(double value, NumericUpDown numeric)
    {
        if (!double.IsFinite(value))
        {
            return numeric.Minimum;
        }

        decimal candidate = (decimal)Math.Clamp(value, (double)numeric.Minimum, (double)numeric.Maximum);
        return candidate;
    }

    private void ClearCustomStyleEditor()
    {
        _suppressCustomStyleSync = true;
        try
        {
            ClearCustomStyleEditorCore();
        }
        finally
        {
            _suppressCustomStyleSync = false;
        }
    }

    /// <summary>
    /// Resets the editor controls to their empty state.
    /// </summary>
    private void ClearCustomStyleEditorCore()
    {
        _selectedCustomStyleKey = null;
        _customDeleteButton.Enabled = false;
        _customRenameButton.Enabled = false;
        _customRenameKeyText.Enabled = false;
        _customStyleEditGroup.Enabled = false;
        _customStyleKeyText.Text = string.Empty;
        _customStyleFillText.Text = string.Empty;
        _customStyleStrokeText.Text = string.Empty;
        _customStyleTextText.Text = string.Empty;
        _customStyleBackgroundText.Text = string.Empty;
        _customFillSwatch.BackColor = SystemColors.Control;
        _customStrokeSwatch.BackColor = SystemColors.Control;
        _customTextSwatch.BackColor = SystemColors.Control;
        _customBackgroundSwatch.BackColor = SystemColors.Control;
        _customHatchPatternCombo.SelectedIndex = -1;
        _customDefaultLabelCombo.SelectedIndex = -1;
        _customStrokeDashCombo.SelectedIndex = -1;
        for (int index = 0; index < _customAllowedLabelList.Items.Count; index++)
        {
            _customAllowedLabelList.SetItemChecked(index, false);
        }

        _customOutlineWidthNumeric.Value = 0m;
        _customActivityHeightNumeric.Value = 0m;
        _customMilestoneSizeNumeric.Value = 0m;
    }

#pragma warning disable CA1303 // Literal strings are UI labels in a WinForms dialog; localization is out of scope for R5.6a.
    private void CustomNewButton_Click(object? sender, EventArgs e)
    {
        string newKey = _customNewKeyText.Text.Trim().ToUpperInvariant();
        _customNewKeyText.Text = string.Empty;

        if (string.IsNullOrWhiteSpace(newKey))
        {
            _warningLabel.Text = "Enter a key for the new custom style.";
            _warningLabel.Visible = true;
            _tabControl.SelectedTab = _tabControl.TabPages[2];
            _ = _customNewKeyText.Focus();
            return;
        }

        if (IsBuiltInCustomKey(newKey))
        {
            _warningLabel.Text = $"Style key '{newKey}' is a built-in preset and cannot be used as a custom style.";
            _warningLabel.Visible = true;
            _tabControl.SelectedTab = _tabControl.TabPages[2];
            return;
        }

        if (_customStyleEdits.ContainsKey(newKey))
        {
            _warningLabel.Text = $"Custom style '{newKey}' already exists.";
            _warningLabel.Visible = true;
            _tabControl.SelectedTab = _tabControl.TabPages[2];
            return;
        }

        _warningLabel.Visible = false;

        // The new style starts from the As-Planned tokens so it renders as a
        // visible entity rather than a degenerate one, and it permits the
        // label positions a span or a milestone both accept. The milestone
        // size starts at ZERO, which means "use the chart's milestone size":
        // it is an override, not a second source of truth, so the chart-wide
        // knob stays live for a style that does not set it.
        //
        // The BAR height starts at zero for the same reason, and for the same
        // contract: zero is "not applicable to this entity kind", so a style
        // that sets no height of its own inherits the height its row's own
        // default style carries (R5.6a). Seeding the code-owned default
        // instead would pin a copied value into the style, and the row would
        // then keep that number even if the kind's own height changed.
        _customStyleEdits[newKey] = new CustomStyleState(
            "#FFFFFF",
            "#000000",
            "#000000",
            GanttHatchPattern.None,
            GanttCatalogues.MetricDefault("StandardOutlinePt"),
            0,
            0,
            GanttLabelPosition.Auto,
            new HashSet<GanttLabelPosition>
            {
                GanttLabelPosition.Auto,
                GanttLabelPosition.Left,
                GanttLabelPosition.Right,
                GanttLabelPosition.Inside,
                GanttLabelPosition.TopLeft,
                GanttLabelPosition.TopRight,
                GanttLabelPosition.BottomLeft,
                GanttLabelPosition.BottomRight,
                GanttLabelPosition.None,
            },
            GanttStrokeDash.Solid,
            string.Empty);
        _ = _customStyleList.Items.Add(newKey);
        _customStyleList.SelectedItem = newKey;
    }
#pragma warning restore CA1303

    /// <summary>
    /// Determines whether two permitted-label sets are the same. A null set and
    /// an empty set are the same (neither permits a position); the comparison
    /// is ordinal so the two sets cannot disagree over case.
    /// </summary>
    /// <param name="left">The first set.</param>
    /// <param name="right">The second set.</param>
    /// <returns>Whether the sets permit the same positions.</returns>
    private static bool SameLabelPositions(
        IReadOnlySet<GanttLabelPosition>? left,
        IReadOnlySet<GanttLabelPosition>? right)
    {
        int leftCount = left?.Count ?? 0;
        int rightCount = right?.Count ?? 0;
        if (leftCount != rightCount)
        {
            return false;
        }

        if (leftCount == 0)
        {
            return true;
        }

        foreach (GanttLabelPosition position in left!)
        {
            if (!right!.Contains(position))
            {
                return false;
            }
        }

        return true;
    }

    /// <summary>
    /// Whether a key names a built-in preset and so cannot be a custom style.
    /// </summary>
    /// <param name="key">The candidate key, already upper-cased by the caller.</param>
    /// <returns>Whether the key names a built-in preset.</returns>
    /// <remarks>
    /// The comparison is CASE-INSENSITIVE, and it has to be. The key fields
    /// force upper case, so the key that arrives here is upper case, while
    /// every one of the seventeen built-in preset keys is mixed case
    /// ("AsPlannedActivity", "DelayEvent", and so on). An ORDINAL comparison
    /// could therefore never match, and the built-in protection was dead code:
    /// typing a built-in's name created a custom style whose key differed
    /// from the built-in's only by case. The catalogue's own key authority is
    /// ordinal, so such a style does not SHADOW the built-in -- the
    /// protection here is a clear refusal rather than a correctness rule, and
    /// the Core still refuses an exact-case collision.
    /// </remarks>
    private static bool IsBuiltInCustomKey(string key) =>
        GanttCatalogues.StylePresets.Any(p =>
            string.Equals(p.StyleKey, key, StringComparison.OrdinalIgnoreCase));

#pragma warning disable CA1303 // Literal strings are UI labels in a WinForms dialog; localization is out of scope for R5.6a.
    private void CustomRenameButton_Click(object? sender, EventArgs e)
    {
        if (_selectedCustomStyleKey is not { } key)
        {
            return;
        }

        string newKey = _customRenameKeyText.Text.Trim().ToUpperInvariant();
        if (newKey.Length == 0)
        {
            _warningLabel.Text = "Enter the new key for the rename.";
            _warningLabel.Visible = true;
            _tabControl.SelectedTab = _tabControl.TabPages[2];
            _ = _customRenameKeyText.Focus();
            return;
        }

        if (string.Equals(newKey, key, StringComparison.Ordinal))
        {
            _warningLabel.Text = $"Custom style '{key}' already has that key.";
            _warningLabel.Visible = true;
            _tabControl.SelectedTab = _tabControl.TabPages[2];
            return;
        }

        if (IsBuiltInCustomKey(newKey))
        {
            _warningLabel.Text = $"Style key '{newKey}' is a built-in preset and cannot be used as a custom style.";
            _warningLabel.Visible = true;
            _tabControl.SelectedTab = _tabControl.TabPages[2];
            return;
        }

        if (_customStyleEdits.ContainsKey(newKey))
        {
            _warningLabel.Text = $"Custom style '{newKey}' already exists.";
            _warningLabel.Visible = true;
            _tabControl.SelectedTab = _tabControl.TabPages[2];
            return;
        }

        // The rename is recorded as a PENDING rename rather than applied to
        // the edit map here, so the map still holds the style under the key
        // the editor is showing. The commit turns it into a single Rename
        // operation, which is what preserves the style's identity -- a row
        // assigned to it keeps the assignment.
        _pendingRenames[key] = newKey;
        _customRenameKeyText.Text = string.Empty;
        _warningLabel.Text = $"Custom style '{key}' will be renamed to '{newKey}'.";
        _warningLabel.Visible = true;
        _tabControl.SelectedTab = _tabControl.TabPages[2];
    }
#pragma warning restore CA1303

    private void CustomDeleteButton_Click(object? sender, EventArgs e)
    {
        if (_selectedCustomStyleKey is not { } key)
        {
            return;
        }

        DialogResult confirm = MessageBox.Show(
            $"Delete custom style '{key}'?",
            "Delete custom style",
            MessageBoxButtons.YesNo,
            MessageBoxIcon.Warning,
            MessageBoxDefaultButton.Button2);
        if (confirm != DialogResult.Yes)
        {
            return;
        }

        _ = _customStyleEdits.Remove(key);
        _customStyleList.Items.Remove(key);
        ClearCustomStyleEditor();
        UpdateCustomStyleListHint();
    }

    private void UpdateCustomStyleListHint()
    {
        bool empty = _customStyleList.Items.Count == 0;
        _customStyleListHint.Visible = empty;
        _customStyleList.Visible = !empty;
        _customStyleListLabel.Visible = !empty;
    }

    private void CustomFillColorButton_Click(object? sender, EventArgs e) => PickCustomColour(_customStyleFillText, _customFillSwatch);
    private void CustomStrokeColorButton_Click(object? sender, EventArgs e) => PickCustomColour(_customStyleStrokeText, _customStrokeSwatch);
    private void CustomTextColorButton_Click(object? sender, EventArgs e) => PickCustomColour(_customStyleTextText, _customTextSwatch);
    private void CustomBackgroundColorButton_Click(object? sender, EventArgs e) => PickCustomColour(_customStyleBackgroundText, _customBackgroundSwatch);

    private void PickCustomColour(TextBox textBox, Panel swatch)
    {
        _colorDialog.Color = TryParseStoredColour(textBox.Text, out Color initial)
            ? initial
            : SystemColors.Control;

        if (_colorDialog.ShowDialog(this) == DialogResult.OK)
        {
            Color color = _colorDialog.Color;
            string hex = $"#{color.R:X2}{color.G:X2}{color.B:X2}";
            textBox.Text = hex;
            swatch.BackColor = color;
        }
    }

    private void CustomStyleColourTextChanged(object? sender, EventArgs e)
    {
        if (_selectedCustomStyleKey is null || _suppressCustomStyleSync)
        {
            return;
        }

        SyncSelectedCustomStyleState();
    }

    /// <summary>
    /// Handles a change to one of the custom style's non-colour properties
    /// (the fill pattern, the outline width, the sizes, the default label
    /// position) by writing the whole style state back to the edit model.
    /// </summary>
    /// <param name="sender">The changed control.</param>
    /// <param name="e">The event arguments.</param>
    private void CustomStylePropertyChanged(object? sender, EventArgs e)
    {
        if (_selectedCustomStyleKey is null || _suppressCustomStyleSync)
        {
            return;
        }

        // The background follows the pattern: choosing a hatch enables it and
        // choosing a solid fill clears it, before the state is written back.
        SyncCustomBackgroundEnabled();
        SyncSelectedCustomStyleState();
    }

    /// <summary>
    /// Rebuilds the default-position combo so it offers exactly the positions
    /// the style permits.
    /// </summary>
    /// <remarks>
    /// R5.6d WI-C: the writer's rule is that the default label position must
    /// be one of the permitted positions, and the reader enforces it. A combo
    /// that offered every position let the user choose a pair the workbook
    /// cannot store, which the write then refused. A default that is no
    /// longer permitted moves to the first position that is, so the edit
    /// never carries an inconsistent pair.
    /// </remarks>
    /// <param name="permitted">The permitted positions.</param>
    private void RebuildDefaultLabelCombo(HashSet<GanttLabelPosition> permitted)
    {
        GanttLabelPosition? current = _customDefaultLabelCombo.SelectedItem is LabelPositionItem selected
            ? selected.Position
            : null;

        _customDefaultLabelCombo.Items.Clear();
        foreach (GanttLabelPosition position in Enum.GetValues<GanttLabelPosition>())
        {
            if (permitted.Contains(position))
            {
                _ = _customDefaultLabelCombo.Items.Add(
                    new LabelPositionItem(position, DescribeLabelPosition(position)));
            }
        }

        List<LabelPositionItem> items = [.. _customDefaultLabelCombo.Items.Cast<LabelPositionItem>()];
        LabelPositionItem? chosen =
            items.FirstOrDefault(item => current is { } position && item.Position == position)
            ?? items.FirstOrDefault();
        _customDefaultLabelCombo.SelectedItem = chosen;
    }

    /// <summary>
    /// Returns the permitted label positions the user has ticked in the
    /// permitted-label list.
    /// </summary>
    /// <returns>The permitted positions.</returns>
    private HashSet<GanttLabelPosition> CheckedAllowedLabelPositions()
    {
        HashSet<GanttLabelPosition> selected = [];
        for (int index = 0; index < _customAllowedLabelList.Items.Count; index++)
        {
            if (_customAllowedLabelList.GetItemChecked(index)
                && _customAllowedLabelList.Items[index] is LabelPositionItem item)
            {
                _ = selected.Add(item.Position);
            }
        }

        return selected;
    }

    /// <summary>
    /// Handles a check/uncheck in the permitted-label list. The list's
    /// <c>ItemCheck</c> event fires <em>before</em> the check state changes, so
    /// the new set is computed from the event's own index and new value rather
    /// than read back from the control.
    /// </summary>
    /// <param name="sender">The list.</param>
    /// <param name="e">The event arguments.</param>
    private void CustomStyleAllowedLabelItemCheck(object? sender, ItemCheckEventArgs e)
    {
        if (_selectedCustomStyleKey is null || _suppressCustomStyleSync)
        {
            return;
        }

        HashSet<GanttLabelPosition> selected = [];
        for (int index = 0; index < _customAllowedLabelList.Items.Count; index++)
        {
            bool isChecked = index == e.Index
                ? e.NewValue == CheckState.Checked
                : _customAllowedLabelList.GetItemChecked(index);
            if (isChecked && _customAllowedLabelList.Items[index] is LabelPositionItem item)
            {
                _ = selected.Add(item.Position);
            }
        }

        // The default follows the permitted set (R5.6d WI-C), so the combo is
        // rebuilt FIRST and the state is then written from the corrected
        // combo. The rebuild's own change event is suppressed, because the
        // list's check state has not changed yet at this point.
        bool wasSuppressed = _suppressCustomStyleSync;
        _suppressCustomStyleSync = true;
        try
        {
            RebuildDefaultLabelCombo(selected);
        }
        finally
        {
            _suppressCustomStyleSync = wasSuppressed;
        }

        _customStyleEdits[_selectedCustomStyleKey] = new CustomStyleState(
            _customStyleFillText.Text,
            _customStyleStrokeText.Text,
            _customStyleTextText.Text,
            SelectedHatchPattern(),
            (double)_customOutlineWidthNumeric.Value,
            (double)_customActivityHeightNumeric.Value,
            (double)_customMilestoneSizeNumeric.Value,
            SelectedDefaultLabelPosition(),
            selected,
            SelectedStrokeDash(),
            SelectedCustomBackground());
    }

    /// <summary>
    /// Copies the current editor values into the edit model for the selected
    /// style. The whole object is written, so every property the editor owns
    /// is carried in the edit and nothing is left to a stale default.
    /// </summary>
    private void SyncSelectedCustomStyleState()
    {
        if (_selectedCustomStyleKey is null)
        {
            return;
        }

        _customStyleEdits[_selectedCustomStyleKey] = new CustomStyleState(
            _customStyleFillText.Text,
            _customStyleStrokeText.Text,
            _customStyleTextText.Text,
            SelectedHatchPattern(),
            (double)_customOutlineWidthNumeric.Value,
            (double)_customActivityHeightNumeric.Value,
            (double)_customMilestoneSizeNumeric.Value,
            SelectedDefaultLabelPosition(),
            SelectedAllowedLabelPositions(),
            SelectedStrokeDash(),
            SelectedCustomBackground());
    }

    /// <summary>
    /// Returns the fill pattern currently selected in the editor.
    /// </summary>
    /// <returns>The selected pattern, or None when nothing is selected.</returns>
    private GanttHatchPattern SelectedHatchPattern() =>
        _customHatchPatternCombo.SelectedItem is HatchPatternItem item
            ? item.Pattern
            : GanttHatchPattern.None;

    /// <summary>
    /// Returns the default label position currently selected in the editor.
    /// </summary>
    /// <returns>The selected position, or Auto when nothing is selected.</returns>
    private GanttLabelPosition SelectedDefaultLabelPosition() =>
        _customDefaultLabelCombo.SelectedItem is LabelPositionItem item
            ? item.Position
            : GanttLabelPosition.Auto;

    /// <summary>
    /// Returns the stroke dash pattern currently selected in the editor.
    /// </summary>
    /// <returns>The selected dash, or Solid when nothing is selected.</returns>
    private GanttStrokeDash SelectedStrokeDash() =>
        _customStrokeDashCombo.SelectedItem is StrokeDashItem item
            ? item.Dash
            : GanttStrokeDash.Solid;

    /// <summary>
    /// Returns the pattern background colour the editor holds, or empty when
    /// the style is not hatched (ADR-0077): a solid fill has one colour, so a
    /// stray background value is never carried into the request.
    /// </summary>
    /// <returns>The background colour text, or empty.</returns>
    private string SelectedCustomBackground() =>
        _customStyleBackgroundText.Enabled ? _customStyleBackgroundText.Text.Trim() : string.Empty;

    /// <summary>
    /// Enables the custom style's background colour only for a pattern fill,
    /// and clears it for a solid one.
    /// </summary>
    private void SyncCustomBackgroundEnabled()
    {
        bool hatched = SelectedHatchPattern() != GanttHatchPattern.None;
        _customStyleBackgroundText.Enabled = hatched;
        _customBackgroundColorButton.Enabled = hatched;
        if (!hatched)
        {
            _customStyleBackgroundText.Text = string.Empty;
            _customBackgroundSwatch.BackColor = SystemColors.Control;
        }
    }

    /// <summary>
    /// Returns the checked label positions in the editor.
    /// </summary>
    /// <returns>The checked positions.</returns>
    private HashSet<GanttLabelPosition> SelectedAllowedLabelPositions()
    {
        HashSet<GanttLabelPosition> selected = [];
        for (int index = 0; index < _customAllowedLabelList.Items.Count; index++)
        {
            if (_customAllowedLabelList.GetItemChecked(index)
                && _customAllowedLabelList.Items[index] is LabelPositionItem item)
            {
                _ = selected.Add(item.Position);
            }
        }

        return selected;
    }

    private void PopulateFromRequest(ThemeEditRequest request)
    {
        // Colours. The master–detail view shows one style at a time, so the
        // workbook's current colours for EVERY style are held in the pending
        // map; the detail panel reads from it when a style is selected.
        //
        // Every built-in style is seeded from the code-owned preset FIRST, so
        // a style the request does not mention keeps its code-owned colours
        // rather than losing them: the writer treats an absent edit as "use
        // the preset", so an unseeded style would silently drop a colour the
        // user had already chosen.
        foreach (GanttStylePreset preset in GanttCatalogues.StylePresets)
        {
            _entityStyleColours[preset.StyleKey] = new EntityStyleColours(
                preset.FillColour,
                preset.StrokeColour,
                preset.TextColour,
                preset.HatchBackgroundColour);
        }

        foreach (ThemeStyleEdit edit in request.StyleEdits)
        {
            _entityStyleColours[edit.StyleKey] = new EntityStyleColours(
                edit.FillColour,
                edit.StrokeColour,
                edit.TextColour,
                edit.HatchBackgroundColour);
        }

        // The grandfathering baseline for the contrast warning: the colours
        // as they stand right now, which are the workbook's own values. It is
        // captured BEFORE the user can change anything, so a pair the user
        // does not touch compares equal to it and is not reported (R5.6 D2).
        foreach (GanttStylePreset preset in GanttCatalogues.StylePresets)
        {
            if (!_entityStyleColours.TryGetValue(preset.StyleKey, out EntityStyleColours? colours))
            {
                continue;
            }

            _originalStyleEdits.Add(new ThemeStyleEdit(
                preset.StyleKey,
                colours.Fill,
                colours.Stroke,
                colours.Text,
                null,
                colours.HatchBackground));
        }

        // The line types. Only the delineator's is user-editable, so only that
        // one carries a value; every other built-in style's dash is
        // code-owned and the reader exact-matches it against the preset.
        foreach (GanttStylePreset preset in GanttCatalogues.StylePresets)
        {
            _entityStyleDashes[preset.StyleKey] = preset.StrokeDash;
        }

        foreach (ThemeStyleEdit edit in request.StyleEdits)
        {
            if (edit.StrokeDash is { } dash && GanttStyleDashPolicy.IsUserEditable(edit.StyleKey))
            {
                _entityStyleDashes[edit.StyleKey] = dash;
            }
        }

        if (_selectedEntityStyleKey is { } selectedKey
            && _entityStyleColours.TryGetValue(selectedKey, out EntityStyleColours? selected))
        {
            _entityFillText.Text = selected.Fill;
            _entityStrokeText.Text = selected.Stroke;
            _entityTextText.Text = selected.Text;
            UpdateSwatch("entityFill", ParseColourOrDefault(selected.Fill));
            UpdateSwatch("entityStroke", ParseColourOrDefault(selected.Stroke));
            UpdateSwatch("entityText", ParseColourOrDefault(selected.Text));
        }

        // Metrics
        foreach (KeyValuePair<string, double> kvp in request.MetricEdits)
        {
            if (_metricNumericUpDowns.TryGetValue(kvp.Key, out NumericUpDown? nud))
            {
                nud.Value = (decimal)kvp.Value;
            }
        }

        // The chart-chrome colours: the workbook's current values, so the
        // dialog shows what the chart actually renders rather than the
        // catalogue default.
        foreach (KeyValuePair<string, string> pair in request.ChromeColourEdits
            ?? new Dictionary<string, string>(StringComparer.Ordinal))
        {
            if (_chromeColourTextBoxes.TryGetValue(pair.Key, out TextBox? txt))
            {
                txt.Text = pair.Value;
                UpdateSwatch(pair.Key, ParseColourOrDefault(pair.Value));
            }
        }

        // Custom styles: load saved styles into the edit dictionary and list so
        // they are visible on the tab and are not spuriously deleted on OK.
        // The whole property set is loaded, not just the colours: an editor
        // that showed only the colours would overwrite the stored pattern,
        // sizes, and label vocabulary with defaults the user never chose.
        foreach (CustomStyleDef def in request.CustomStyleDefs ?? [])
        {
            _customStyleEdits[def.StyleKey] = new CustomStyleState(
                def.FillColour,
                def.StrokeColour,
                def.TextColour,
                def.HatchPattern,
                def.StandardOutlinePt,
                def.ActivityHeightPt,
                def.MilestoneSizePt,
                def.DefaultLabelPosition,
                def.AllowedLabelPositions,
                def.StrokeDash,
                def.HatchBackgroundColour);
            _ = _customStyleList.Items.Add(def.StyleKey);
        }
        UpdateCustomStyleListHint();
    }

    private void OkButton_Click(object? sender, EventArgs e)
    {
        if (!TryAcceptColourEdits())
        {
            return;
        }

        ThemeEditRequest request = BuildThemeEditRequest();
        if (!TryValidateRequest(request))
        {
            return;
        }

        ApplyWriteThenWarn(request);
    }

    /// <summary>
    /// Validates every editable colour box and each custom style's permitted-label
    /// set. A refusal shows the message, focuses the offending control and declines
    /// the close, so nothing is built and nothing is written.
    /// </summary>
    /// <returns>Whether every edit is acceptable.</returns>
    private bool TryAcceptColourEdits()
    {
        // Validate all colour text boxes. Surrounding whitespace is trimmed
        // first: the strict rule is exactly seven characters, so a stray
        // space would otherwise be refused where the user meant the colour
        // they typed - and the trimmed value is what the workbook stores.
        foreach (KeyValuePair<string, TextBox> kvp in _colorTextBoxes)
        {
            kvp.Value.Text = kvp.Value.Text.Trim();
            if (!string.IsNullOrEmpty(kvp.Value.Text) && !TryParseStoredColour(kvp.Value.Text, out _))
            {
                _warningLabel.Text = $"Invalid colour '{kvp.Value.Text}' for {kvp.Key}. Use uppercase #RRGGBB.";
                _warningLabel.Visible = true;
                _tabControl.SelectedTab = _tabControl.TabPages[0];
                _ = kvp.Value.Focus();
                DialogResult = DialogResult.None;
                return false;
            }
        }

        // Validate custom style colours
        _customStyleFillText.Text = _customStyleFillText.Text.Trim();
        _customStyleStrokeText.Text = _customStyleStrokeText.Text.Trim();
        _customStyleTextText.Text = _customStyleTextText.Text.Trim();
        if (!string.IsNullOrEmpty(_customStyleFillText.Text) && !TryParseStoredColour(_customStyleFillText.Text, out _))
        {
            _warningLabel.Text = "Invalid custom style fill colour '" + _customStyleFillText.Text + "'. Use uppercase #RRGGBB.";
            _warningLabel.Visible = true;
            _tabControl.SelectedTab = _tabControl.TabPages[2];
            _customStyleEditGroup.Enabled = true;
            _ = _customStyleFillText.Focus();
            DialogResult = DialogResult.None;
            return false;
        }
        if (!string.IsNullOrEmpty(_customStyleStrokeText.Text) && !TryParseStoredColour(_customStyleStrokeText.Text, out _))
        {
            _warningLabel.Text = "Invalid custom style stroke colour '" + _customStyleStrokeText.Text + "'. Use uppercase #RRGGBB.";
            _warningLabel.Visible = true;
            _tabControl.SelectedTab = _tabControl.TabPages[2];
            _customStyleEditGroup.Enabled = true;
            _ = _customStyleStrokeText.Focus();
            DialogResult = DialogResult.None;
            return false;
        }
        if (!string.IsNullOrEmpty(_customStyleTextText.Text) && !TryParseStoredColour(_customStyleTextText.Text, out _))
        {
            _warningLabel.Text = "Invalid custom style text colour '" + _customStyleTextText.Text + "'. Use uppercase #RRGGBB.";
            _warningLabel.Visible = true;
            _tabControl.SelectedTab = _tabControl.TabPages[2];
            _customStyleEditGroup.Enabled = true;
            _ = _customStyleTextText.Focus();
            DialogResult = DialogResult.None;
            return false;
        }

        // Validate the chart-chrome colours. A malformed one is refused with
        // the offending row focused, so the user fixes the colour they typed
        // rather than finding a silent substitution in the rendered chart.
        foreach (KeyValuePair<string, TextBox> kvp in _chromeColourTextBoxes)
        {
            kvp.Value.Text = kvp.Value.Text.Trim();
            if (!string.IsNullOrEmpty(kvp.Value.Text) && !TryParseStoredColour(kvp.Value.Text, out _))
            {
                _warningLabel.Text = "Invalid chart colour '" + kvp.Value.Text + "' for "
                    + GanttChartChrome.DisplayLabelFor(ChromeRoleFor(kvp.Key))
                    + ". Use uppercase #RRGGBB.";
                _warningLabel.Visible = true;
                _tabControl.SelectedTab = _tabControl.TabPages[1];
                _ = kvp.Value.Focus();
                DialogResult = DialogResult.None;
                return false;
            }
        }

        // A custom style must permit at least one label position, and its
        // default must be one of them: the writer refuses that pair, so it is
        // refused here with the list focused rather than after the write
        // (R5.6d WI-C).
        foreach (KeyValuePair<string, CustomStyleState> edit in _customStyleEdits)
        {
            if (edit.Value.AllowedLabelPositions.Count == 0)
            {
                _warningLabel.Text = "Custom style '" + edit.Key
                    + "' must permit at least one label position.";
                _warningLabel.Visible = true;
                _tabControl.SelectedTab = _tabControl.TabPages[2];
                _customStyleEditGroup.Enabled = true;
                _ = _customAllowedLabelList.Focus();
                DialogResult = DialogResult.None;
                return false;
            }
        }

        return true;
    }

    /// <summary>
    /// Builds the request from the form's current state: the metric values, the
    /// three style groups, and the custom-style create, update, rename and delete
    /// edits.
    /// </summary>
    /// <returns>The assembled request, before validation.</returns>
    /// <remarks>
    /// Each group is built by its own step, so a reader can check one diffing rule without
    /// holding the other three in their head. The steps read the form's own collections, so
    /// they stay on the form rather than moving to a type that would only receive six
    /// collections back.
    /// </remarks>
    private ThemeEditRequest BuildThemeEditRequest()
    {
        // The pending colours for the style on screen are captured first, so an edit the
        // user made just before pressing OK is not lost.
        CaptureSelectedEntityColours();

        return new ThemeEditRequest(
            BuildStyleEdits(),
            BuildMetricEdits(),
            BuildCustomStyleEdits(),
            null,
            BuildChromeColourEdits());
    }

    /// <summary>Collects every metric the dialog is editing, keyed by its setting token.</summary>
    /// <returns>The metric edits.</returns>
    private Dictionary<string, double> BuildMetricEdits()
    {
        Dictionary<string, double> metricEdits = [];
        foreach (KeyValuePair<string, NumericUpDown> kvp in _metricNumericUpDowns)
        {
            metricEdits[kvp.Key] = (double)kvp.Value.Value;
        }

        return metricEdits;
    }

    /// <summary>Collects the built-in style colours the user changed.</summary>
    /// <returns>The style edits; a style with no colour pending is omitted.</returns>
    private List<ThemeStyleEdit> BuildStyleEdits()
    {
        List<ThemeStyleEdit> styleEdits = [];
        foreach (GanttStylePreset preset in GanttCatalogues.StylePresets)
        {
            if (!_entityStyleColours.TryGetValue(preset.StyleKey, out EntityStyleColours? colours))
            {
                continue;
            }

            string fill = colours.Fill;
            string stroke = colours.Stroke;
            string text = colours.Text;
            string background = colours.HatchBackground;

            if (fill.Length > 0 || stroke.Length > 0 || text.Length > 0 || background.Length > 0)
            {
                // The line type is carried only for the delineator, whose dash
                // the reader projects from the row rather than exact-matching
                // it against the preset. Every other built-in style keeps its
                // code-owned dash.
                GanttStrokeDash? dash = GanttStyleDashPolicy.IsUserEditable(preset.StyleKey)
                    ? PendingDash(preset.StyleKey, preset.StrokeDash)
                    : null;

                styleEdits.Add(new ThemeStyleEdit(preset.StyleKey, fill, stroke, text, dash, background));
            }
        }

        return styleEdits;
    }

    /// <summary>Collects the rename, delete, create and update edits for the custom styles.</summary>
    /// <returns>The custom-style edits, in the order the writer expects them.</returns>
    private List<CustomStyleEdit> BuildCustomStyleEdits()
    {
        // Renames FIRST, so a renamed style is not ALSO reported as a delete of its old key
        // plus a create of its new one. The rename carries the style's properties, so the
        // create that would follow it is suppressed for the new key.
        List<CustomStyleEdit> renames = BuildCustomStyleRenames(out HashSet<string> renamedToKeys);
        List<CustomStyleEdit> deletes = BuildCustomStyleDeletes();
        List<CustomStyleEdit> createsAndUpdates = BuildCustomStyleCreatesAndUpdates(renamedToKeys);
        return [.. renames, .. deletes, .. createsAndUpdates];
    }

    /// <summary>Collects one rename edit per pending rename that still has a style.</summary>
    /// <param name="renamedToKeys">Receives the new keys, so a rename is not also a create.</param>
    /// <returns>The rename edits.</returns>
    private List<CustomStyleEdit> BuildCustomStyleRenames(out HashSet<string> renamedToKeys)
    {
        List<CustomStyleEdit> renames = [];
        renamedToKeys = new HashSet<string>(StringComparer.Ordinal);
        foreach (KeyValuePair<string, string> rename in _pendingRenames)
        {
            if (!_customStyleEdits.TryGetValue(rename.Key, out CustomStyleState? state))
            {
                // The style was deleted after the rename was asked for, so the
                // rename has nothing to rename.
                continue;
            }

            renames.Add(new CustomStyleEdit(
                CustomStyleOperation.Rename,
                rename.Key,
                NewStyleKey: rename.Value,
                DisplayName: rename.Value,
                FillColour: state.Fill,
                StrokeColour: state.Stroke,
                TextColour: state.Text,
                HatchPattern: state.HatchPattern,
                StandardOutlinePt: state.StandardOutlinePt,
                ActivityHeightPt: state.ActivityHeightPt,
                MilestoneSizePt: state.MilestoneSizePt,
                DefaultLabelPosition: state.DefaultLabelPosition,
                AllowedLabelPositions: state.AllowedLabelPositions,
                StrokeDash: state.StrokeDash,
                HatchBackgroundColour: state.HatchBackground));
            _ = renamedToKeys.Add(rename.Value);
        }

        return renames;
    }

    /// <summary>Collects one delete edit per original custom style that is gone and not renamed.</summary>
    /// <returns>The delete edits.</returns>
    /// <remarks>
    /// A renamed style's OLD key still exists in the workbook -- under its new name -- so
    /// deleting it would remove the style the rename just produced.
    /// </remarks>
    private List<CustomStyleEdit> BuildCustomStyleDeletes()
    {
        List<CustomStyleEdit> deletes = [];
        foreach (CustomStyleDef original in _originalCustomDefs)
        {
            if (!_customStyleEdits.ContainsKey(original.StyleKey)
                && !_pendingRenames.ContainsKey(original.StyleKey))
            {
                deletes.Add(new CustomStyleEdit(CustomStyleOperation.Delete, original.StyleKey));
            }
        }

        return deletes;
    }

    /// <summary>Collects a create for a new key and an update for a changed existing one.</summary>
    /// <param name="renamedToKeys">The new keys a rename already carries.</param>
    /// <returns>The create and update edits.</returns>
    /// <remarks>
    /// A style that is being RENAMED is not also created or updated: the Rename operation
    /// already carries its properties, and a second edit for the same style would be a
    /// duplicate key in the request.
    /// </remarks>
    private List<CustomStyleEdit> BuildCustomStyleCreatesAndUpdates(HashSet<string> renamedToKeys)
    {
        List<CustomStyleEdit> edits = [];
        foreach (KeyValuePair<string, CustomStyleState> kvp in _customStyleEdits)
        {
            string key = kvp.Key;
            if (_pendingRenames.ContainsKey(key) || renamedToKeys.Contains(key))
            {
                continue;
            }

            CustomStyleState state = kvp.Value;
            CustomStyleDef? original = _originalCustomDefs.FirstOrDefault(d => d.StyleKey == key);
            if (original is null)
            {
                edits.Add(new CustomStyleEdit(
                    CustomStyleOperation.Create,
                    key,
                    DisplayName: key,
                    FillColour: state.Fill,
                    StrokeColour: state.Stroke,
                    TextColour: state.Text,
                    HatchPattern: state.HatchPattern,
                    StandardOutlinePt: state.StandardOutlinePt,
                    ActivityHeightPt: state.ActivityHeightPt,
                    MilestoneSizePt: state.MilestoneSizePt,
                    DefaultLabelPosition: state.DefaultLabelPosition,
                    AllowedLabelPositions: state.AllowedLabelPositions,
                    StrokeDash: state.StrokeDash,
                    HatchBackgroundColour: state.HatchBackground));
            }
            else if (original.FillColour != state.Fill
                || original.StrokeColour != state.Stroke
                || original.TextColour != state.Text
                || original.HatchPattern != state.HatchPattern
                || original.StandardOutlinePt != state.StandardOutlinePt
                || original.ActivityHeightPt != state.ActivityHeightPt
                || original.MilestoneSizePt != state.MilestoneSizePt
                || original.DefaultLabelPosition != state.DefaultLabelPosition
                || original.StrokeDash != state.StrokeDash
                || original.HatchBackgroundColour != state.HatchBackground
                || (original.AllowedLabelPositions is not null
                    && !SameLabelPositions(original.AllowedLabelPositions, state.AllowedLabelPositions)))
            {
                // A change on an existing key is an upsert by key: the key is
                // unchanged, so it can never collide with another key
                // (R5.6a D1). A Rename with identical old/new key would
                // falsely fail the request's duplicate-key check.
                edits.Add(new CustomStyleEdit(
                    CustomStyleOperation.Update,
                    key,
                    DisplayName: key,
                    FillColour: state.Fill,
                    StrokeColour: state.Stroke,
                    TextColour: state.Text,
                    HatchPattern: state.HatchPattern,
                    StandardOutlinePt: state.StandardOutlinePt,
                    ActivityHeightPt: state.ActivityHeightPt,
                    MilestoneSizePt: state.MilestoneSizePt,
                    DefaultLabelPosition: state.DefaultLabelPosition,
                    AllowedLabelPositions: state.AllowedLabelPositions,
                    StrokeDash: state.StrokeDash,
                    HatchBackgroundColour: state.HatchBackground));
            }
        }

        return edits;
    }

    /// <summary>Collects the chart-chrome colours the user set.</summary>
    /// <returns>The chrome-colour edits.</returns>
    /// <remarks>
    /// A colour left at the catalogue default is still carried: the setting's stored value is
    /// the workbook's own, and the writer preserves it either way.
    /// </remarks>
    private Dictionary<string, string> BuildChromeColourEdits()
    {
        Dictionary<string, string> chromeColourEdits = [];
        foreach (KeyValuePair<string, TextBox> kvp in _chromeColourTextBoxes)
        {
            string text = kvp.Value.Text.Trim();
            if (text.Length > 0)
            {
                chromeColourEdits[kvp.Key] = text;
            }
        }

        return chromeColourEdits;
    }

    /// <summary>
    /// Validates the assembled request, showing the first refusal.
    /// </summary>
    /// <param name="request">The request to validate.</param>
    /// <returns>Whether the request may be written.</returns>
    private bool TryValidateRequest(ThemeEditRequest request)
    {
        if (!ThemeEditRequest.TryValidate(request, out _, out string? msg))
        {
            _warningLabel.Text = msg ?? "Invalid theme edit.";
            _warningLabel.Visible = true;
            DialogResult = DialogResult.None;
            return false;
        }

        return true;
    }

    /// <summary>
    /// Writes the request when the dialog owns the write, surfaces the contrast
    /// warning without blocking that write, and closes only after the
    /// acknowledgement that follows a fresh warning.
    /// </summary>
    /// <param name="request">The validated request.</param>
    private void ApplyWriteThenWarn(ThemeEditRequest request)
    {

        // R5.6 D2: the contrast warning is ADVISORY and never blocks the
        // write, but it must be VISIBLE -- the user has to see it, or it is
        // not a warning. It used to be computed and then thrown away by the
        // `DialogResult = OK` below, so the dialog closed with the message
        // set but never on screen.
        //
        // The order matters and is the whole point of the change:
        //
        //   1. The write happens FIRST, so the warning never blocks it.
        //   2. The warning is then shown and the dialog STAYS OPEN, so the
        //      user reads it against the colours they just chose.
        //   3. The next OK is the acknowledgement: the same warning is not
        //      shown twice, so the dialog closes.
        IReadOnlyList<string> warnings = ThemeEditRequest.ContrastWarnings(request, _originalStyleEdits);
        string warningText = string.Join("; ", warnings);

        bool alreadyShown = string.Equals(warningText, _shownWarningText, StringComparison.Ordinal);
        if (warnings.Count > 0 && !alreadyShown)
        {
            _shownWarningText = warningText;
            _warningLabel.Text = warningText;
            _warningLabel.Visible = true;
        }

        // The write is performed before the warning is surfaced, so the
        // warning is genuinely advisory: it reports a fact about what was
        // written, it does not gate it.
        _validatedRequest = request;
        if (_write is { } write)
        {
            WroteRequest = true;

            // The acknowledgement OK must not write AGAIN. The first OK
            // already applied the change; the second is the user saying "I
            // have seen the warning". Writing twice would apply the same
            // request to the workbook twice, which is a second source of
            // truth about how many times the user's change was written.
            if (!alreadyShown)
            {
                if (!write(request))
                {
                    // The write was refused. The dialog closes so the caller
                    // can report the refusal, which is how it behaved when the
                    // caller owned the write.
                    _validatedRequest = null;
                    DialogResult = DialogResult.OK;
                    return;
                }
            }
        }

        if (warnings.Count > 0 && !alreadyShown)
        {
            DialogResult = DialogResult.None;
            return;
        }

        DialogResult = DialogResult.OK;
    }

    /// <summary>
    /// Resets every editable theme field to the built-in default so that
    /// clicking OK overwrites all custom theme entries with the code-owned
    /// presets and metric defaults. Runs on the STA thread; never throws.
    /// </summary>
    private void ResetButton_Click(object? sender, EventArgs e)
    {
        // Resetting overwrites every custom theme entry, so confirm first.
        DialogResult confirm = MessageBox.Show(
            "Reset all theme colours and metric defaults to the built-in values? This overwrites all custom entries.",
            "Reset theme to default",
            MessageBoxButtons.YesNo,
            MessageBoxIcon.Warning,
            MessageBoxDefaultButton.Button2);
        if (confirm != DialogResult.Yes)
        {
            return;
        }

        ApplyCodeOwnedDefaults();
    }

    /// <summary>
    /// Restores every code-owned default the dialog can edit: the built-in
    /// styles' colours and line types, the chart-chrome colours, and the
    /// chart-wide metrics. Runs on the STA thread; never throws.
    /// </summary>
    /// <remarks>
    /// The reset must put the PRESET back, not blank the colour: an empty
    /// colour means "no fill" to the writer, so the earlier behaviour removed
    /// the colour instead of restoring it.
    /// </remarks>
    private void ApplyCodeOwnedDefaults()
    {
        // Restore the code-owned preset values for every built-in style.
        foreach (GanttStylePreset preset in GanttCatalogues.StylePresets)
        {
            _entityStyleColours[preset.StyleKey] = new EntityStyleColours(
                preset.FillColour,
                preset.StrokeColour,
                preset.TextColour,
                preset.HatchBackgroundColour);
            _entityStyleDashes[preset.StyleKey] = preset.StrokeDash;
        }

        // The chart-chrome colours go back to the catalogue defaults too, so
        // a reset really does return the chart to the shipped look.
        foreach (GanttChartChromeRole role in GanttChartChrome.Roles)
        {
            string key = GanttChartChrome.SettingKeyFor(role);
            if (_chromeColourTextBoxes.TryGetValue(key, out TextBox? chromeText))
            {
                chromeText.Text = GanttChartChrome.DefaultHexFor(role);
                UpdateSwatch(key, ParseColourOrDefault(chromeText.Text));
            }
        }

        // Reset every editable metric to its catalogue default.
        foreach (KeyValuePair<string, NumericUpDown> kvp in _metricNumericUpDowns)
        {
            GanttMetricToken? token = GanttCatalogues.Metrics
                .FirstOrDefault(t => string.Equals(t.Name, kvp.Key, StringComparison.Ordinal));
            if (token is not null)
            {
                kvp.Value.Value = (decimal)token.DefaultValue;
            }
        }

        // The detail panel shows one style at a time, so it is refreshed from
        // the restored values.
        if (_selectedEntityStyleKey is { } selectedKey)
        {
            ShowEntityStyle(selectedKey);
        }

        _warningLabel.Visible = false;
    }
}
