using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using GanttCreator.Core;
using GanttCreator.Core.Paste;

namespace GanttCreator.AddIn;

/// <summary>
/// The paste preview: the parsed lines, the silent-path summary, the row-handling options and
/// an Include checkbox per line. Shown only when the silent path is not high-confidence or the
/// split-button menu forced it. It mutates nothing; the command writes after OK.
/// </summary>
[SuppressMessage(
    "Microsoft.Usage",
    "CA2213:DisposableFieldsShouldBeDisposed",
    Justification = "Every field is added to the form's Controls collection, which disposes it with the form.")]
internal sealed class PastePreviewForm : Form
{
    private readonly Func<string, PasteParseOptions, PasteParseResult> _parse;
    private readonly string _text;
    private readonly TextBox _summary;
    private readonly DataGridView _grid;
    private readonly ComboBox _profile;
    private readonly ComboBox _blank;
    private readonly ComboBox _footer;
    private readonly ComboBox _wbs;
    private readonly CheckBox _includeActivityId;
    private readonly ComboBox _dateRole;
    private readonly ComboBox _dateGrouping;
    private readonly Label _placement;
    private readonly Button _paste;
    private readonly Button _cancel;
    private readonly Dictionary<int, bool> _includeStates = [];
    private readonly Dictionary<int, GanttEntityType> _typeOverrides = [];
    private int _typeColumnIndex = -1;
    private bool _dateGroupingDirty;
    private bool _rebuilding;
    private PasteParseResult _result;

    [SuppressMessage(
        "Microsoft.Globalization",
        "CA1303:Do not pass literals as localized parameters",
        Justification = "Dialog UI strings are not localized in this release.")]
    internal PastePreviewForm(
        PasteParseResult initial,
        string text,
        Func<string, PasteParseOptions, PasteParseResult> parse)
    {
        _parse = parse;
        _text = text;
        _result = initial;

        Text = "Paste activities";
        FormBorderStyle = FormBorderStyle.Sizable;
        StartPosition = FormStartPosition.CenterParent;
        MinimizeBox = false;
        MaximizeBox = false;
        ShowInTaskbar = false;
        Width = 1040;
        Height = 640;
        MinimumSize = new Size(760, 440);

        _summary = new TextBox
        {
            Dock = DockStyle.Fill,
            Multiline = true,
            ReadOnly = true,
            ScrollBars = ScrollBars.Vertical,
            TabStop = true,
            AccessibleName = "Paste summary",
            AccessibleDescription = "The row counts and the number of rows that will be written.",
        };

        _profile = NewCombo("Profile", ["Auto", "P6", "Generic"], 0);
        _blank = NewCombo("Blank rows", ["Spacer", "Ignore"], 0);
        _footer = NewCombo("Footer rows", ["Ignore", "Spacer"], 0);
        _wbs = NewCombo("P6 WBS rows", ["Spacer", "Ignore", "Activity when dated"], 0);
        _includeActivityId = new CheckBox
        {
            Text = "Write Activity ID",
            Checked = true,
            AutoSize = true,
            AccessibleName = "Write Activity ID",
            AccessibleDescription = "Writes the Activity ID column when the header maps it.",
        };
        _dateRole = NewCombo("Date columns", ["Auto", "Planned", "Actual"], 0);
        _dateGrouping = NewCombo("Date order", ["Day first", "Month first"], 0);
        _placement = new Label
        {
            AutoSize = true,
            Margin = new Padding(8, 6, 2, 0),
            Text = "Placement: below the selected body row, or at the end of the table.",
            AccessibleName = "Placement",
        };

        FlowLayoutPanel options = new()
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            WrapContents = true,
            Padding = new Padding(4),
            AccessibleName = "Row handling",
        };
        AddOption(options, "Profile", _profile);
        AddOption(options, "Blank rows", _blank);
        AddOption(options, "Footer rows", _footer);
        AddOption(options, "P6 WBS rows", _wbs);
        options.Controls.Add(_includeActivityId);
        AddOption(options, "Date columns", _dateRole);
        AddOption(options, "Date order", _dateGrouping);

        _grid = new DataGridView
        {
            Dock = DockStyle.Fill,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            AllowUserToResizeRows = false,
            AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            MultiSelect = false,
            RowHeadersVisible = false,
            AccessibleName = "Pasted rows",
            AccessibleDescription = "Every parsed line, its kind, its type and its status.",
        };
        _ = _grid.Columns.Add(new DataGridViewCheckBoxColumn
        {
            HeaderText = "Include",
            Width = 60,
            ReadOnly = false,
        });
        AddTextColumn("Line", 55);
        AddTextColumn("Kind", 80);
        AddTextColumn("Description", 200);
        AddTextColumn("Start", 85);
        AddTextColumn("Finish", 85);
        AddTextColumn("Activity ID", 85);
        AddTypeColumn(130);
        AddTextColumn("Status", 150);
        AddTextColumn("Reason", 200);

        _paste = new Button
        {
            Text = "&Paste",
            DialogResult = DialogResult.None,
            AutoSize = true,
            AccessibleName = "Paste",
        };
        _cancel = new Button
        {
            Text = "Cancel",
            DialogResult = DialogResult.Cancel,
            AutoSize = true,
            AccessibleName = "Cancel",
        };
        _paste.Click += OnPasteClick;
        AcceptButton = _paste;
        CancelButton = _cancel;

        FlowLayoutPanel buttons = new()
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.RightToLeft,
            AutoSize = true,
            Padding = new Padding(4),
        };
        buttons.Controls.Add(_cancel);
        buttons.Controls.Add(_paste);

        TableLayoutPanel root = new()
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 5,
        };
        _ = root.RowStyles.Add(new RowStyle(SizeType.Absolute, 70));
        _ = root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        _ = root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        _ = root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        _ = root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.Controls.Add(_summary, 0, 0);
        root.Controls.Add(options, 0, 1);
        root.Controls.Add(_placement, 0, 2);
        root.Controls.Add(_grid, 0, 3);
        root.Controls.Add(buttons, 0, 4);
        Controls.Add(root);

        _profile.SelectedIndexChanged += OnOptionChanged;
        _blank.SelectedIndexChanged += OnOptionChanged;
        _footer.SelectedIndexChanged += OnOptionChanged;
        _wbs.SelectedIndexChanged += OnOptionChanged;
        _includeActivityId.CheckedChanged += OnOptionChanged;
        _dateRole.SelectedIndexChanged += OnOptionChanged;
        _dateGrouping.SelectedIndexChanged += OnDateGroupingChanged;
        _grid.CellValueChanged += OnGridCellChanged;
        _grid.CurrentCellDirtyStateChanged += OnCellDirtyStateChanged;

        Rebuild();
    }

    /// <summary>The rows the analyst left included, in paste order.</summary>
    internal IReadOnlyList<GanttRowDto> Result { get; private set; } = [];

    private static ComboBox NewCombo(string name, string[] items, int selected)
    {
        ComboBox combo = new()
        {
            DropDownStyle = ComboBoxStyle.DropDownList,
            Width = 130,
            AccessibleName = name,
        };
        combo.Items.AddRange(items);
        combo.SelectedIndex = selected;
        return combo;
    }

    private static void AddOption(FlowLayoutPanel panel, string label, Control control)
    {
        Label caption = new()
        {
            Text = label,
            AutoSize = true,
            Margin = new Padding(8, 6, 2, 0),
        };
        panel.Controls.Add(caption);
        panel.Controls.Add(control);
    }

    private void AddTextColumn(string header, int width)
    {
        _ = _grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            HeaderText = header,
            Width = width,
            ReadOnly = true,
            SortMode = DataGridViewColumnSortMode.NotSortable,
        });
    }

    [SuppressMessage(
        "Microsoft.Globalization",
        "CA1303:Do not pass literals as localized parameters",
        Justification = "Dialog UI strings are not localized in this release.")]
    private void AddTypeColumn(int width)
    {
        _typeColumnIndex = _grid.Columns.Add(new DataGridViewTextBoxColumn
        {
            HeaderText = "Type",
            Width = width,
            ReadOnly = true,
            SortMode = DataGridViewColumnSortMode.NotSortable,
        });
    }

    private void OnOptionChanged(object? sender, EventArgs e) => Rebuild();

    private void OnDateGroupingChanged(object? sender, EventArgs e)
    {
        _dateGroupingDirty = true;
        Rebuild();
    }

    private void OnCellDirtyStateChanged(object? sender, EventArgs e)
    {
        if (_grid.IsCurrentCellDirty && _grid.CurrentCell is DataGridViewComboBoxCell)
        {
            _ = _grid.CommitEdit(DataGridViewDataErrorContexts.Commit);
        }
    }

    private void OnGridCellChanged(object? sender, DataGridViewCellEventArgs e)
    {
        if (_rebuilding || e.RowIndex < 0 || e.ColumnIndex != _typeColumnIndex)
        {
            return;
        }

        if (_grid.Rows[e.RowIndex].Tag is not PasteDraftRow { Kind: PasteRowKind.Data } row)
        {
            return;
        }

        if (_grid.Rows[e.RowIndex].Cells[_typeColumnIndex].Value is not string text
            || !EntityTypeCatalog.TryParse(text, out GanttEntityType type))
        {
            return;
        }

        if (type != row.Type)
        {
            _typeOverrides[row.InputLineNumber] = type;

            // Rebuilding inside CellValueChanged clears the row that is still committing
            // the edit; defer it to the next message loop turn.
            _ = BeginInvoke(new Action(() =>
            {
                if (!IsDisposed)
                {
                    Rebuild();
                }
            }));
        }
    }

    private PasteParseOptions CurrentOptions() => new()
    {
        ProfileOverride = _profile.SelectedIndex switch
        {
            1 => PasteProfile.P6,
            2 => PasteProfile.Generic,
            _ => null,
        },
        IncludeActivityId = _includeActivityId.Checked,
        BlankRows = _blank.SelectedIndex == 0
            ? PasteBlankRowHandling.Spacer
            : PasteBlankRowHandling.Ignore,
        FooterRows = _footer.SelectedIndex == 0
            ? PasteFooterRowHandling.Ignore
            : PasteFooterRowHandling.Spacer,
        WbsRows = _wbs.SelectedIndex switch
        {
            0 => PasteWbsRowHandling.Spacer,
            1 => PasteWbsRowHandling.Ignore,
            _ => PasteWbsRowHandling.Activity,
        },
        DateRole = _dateRole.SelectedIndex switch
        {
            1 => PasteDateRole.Planned,
            2 => PasteDateRole.Actual,
            _ => PasteDateRole.Auto,
        },
        DateGrouping = _dateGrouping.SelectedIndex == 1
            ? PasteDateGrouping.MonthFirst
            : PasteDateGrouping.DayFirst,
        DateGroupingIsExplicit = _dateGroupingDirty,
        TypeOverrides = new Dictionary<int, GanttEntityType>(_typeOverrides),
    };

    private void Rebuild()
    {
        CaptureIncludeStates();
        _result = _parse(_text, CurrentOptions());
        _summary.Text = BuildSummary(_result);
        _placement.Text = DescribePlacement(_result);

        _rebuilding = true;
        try
        {
            _grid.Rows.Clear();
            foreach (PasteDraftRow row in _result.Rows)
            {
                if (row.Kind is PasteRowKind.Header or PasteRowKind.Preamble)
                {
                    continue;
                }

                bool included = _includeStates.TryGetValue(row.InputLineNumber, out bool saved)
                    ? saved
                    : row.Dto is not null && row.IsIncluded;
                int index = _grid.Rows.Add(
                    included,
                    row.InputLineNumber.ToString(CultureInfo.InvariantCulture),
                    row.Kind.ToString(),
                    row.Description,
                    row.Start?.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) ?? string.Empty,
                    row.Finish?.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) ?? string.Empty,
                    row.ActivityId ?? string.Empty,
                    row.TypeDisplayName,
                    StatusOf(row),
                    row.Reason ?? string.Empty);
                _grid.Rows[index].Tag = row;

                if (row.Kind == PasteRowKind.Data)
                {
                    _grid.Rows[index].Cells[_typeColumnIndex] = TypeCell(row);
                }
            }
        }
        finally
        {
            _rebuilding = false;
        }

        _paste.Enabled = _result.Rows.Any(static row => row.Dto is not null && row.IsIncluded);
    }

    private void CaptureIncludeStates()
    {
        if (_rebuilding)
        {
            return;
        }

        foreach (DataGridViewRow gridRow in _grid.Rows)
        {
            if (gridRow.Tag is PasteDraftRow row)
            {
                _includeStates[row.InputLineNumber] = gridRow.Cells[0].Value is true;
            }
        }
    }

    private static DataGridViewComboBoxCell TypeCell(PasteDraftRow row)
    {
        DataGridViewComboBoxCell cell = new() { FlatStyle = FlatStyle.Flat };
        bool span = row.Start is not null && row.Finish is not null;
        foreach (GanttEntityType type in Enum.GetValues<GanttEntityType>())
        {
            EntityTypeDefinition? definition = EntityTypeCatalog.GetDefinition(type);
            if (definition is null
                || definition.RequiresStyleKey
                || type is GanttEntityType.CriticalInterval or GanttEntityType.Delineator)
            {
                continue;
            }

            EntityDateMode wanted = span ? EntityDateMode.StartFinish : EntityDateMode.StartOnly;
            if (definition.DateMode != wanted)
            {
                continue;
            }

            _ = cell.Items.Add(definition.DisplayName);
        }

        if (!cell.Items.Contains(row.TypeDisplayName))
        {
            _ = cell.Items.Add(row.TypeDisplayName);
        }

        cell.Value = row.TypeDisplayName;
        return cell;
    }

    private static string BuildSummary(PasteParseResult result)
    {
        string preambleLines = string.Join(
            ", ",
            result.Rows
                .Where(static row => row.Kind == PasteRowKind.Preamble)
                .Select(static row => row.InputLineNumber.ToString(CultureInfo.InvariantCulture)));
        string counts = string.Create(
            CultureInfo.InvariantCulture,
            $"{result.Summary.DataRows} data | {result.Summary.BlankRows} blank | "
            + $"{result.Summary.FooterRows} footer | {result.Summary.WbsRows} WBS | "
            + $"{result.Summary.MalformedRows} malformed | {result.Summary.InvalidRows} invalid");
        string write = string.Create(
            CultureInfo.InvariantCulture,
            $"Rows to write: {result.Summary.RowsToWrite} | Preamble skipped: {result.Summary.PreambleLines}");
        string skipped = preambleLines.Length == 0
            ? string.Empty
            : $" (lines {preambleLines})";
        return counts + Environment.NewLine + write + skipped;
    }

    private static string DescribePlacement(PasteParseResult result) =>
        result.IsHighConfidence
            ? "Placement: below the selected body row, or at the end of the table."
            : "Placement: below the selected body row, or at the end of the table. Review the rows before pasting.";

    private static string StatusOf(PasteDraftRow row) =>
        row.Warnings.Count == 0 ? "OK" : string.Join("; ", row.Warnings);

    private void OnPasteClick(object? sender, EventArgs e)
    {
        List<GanttRowDto> selected = [];
        foreach (DataGridViewRow gridRow in _grid.Rows)
        {
            if (gridRow.Cells[0].Value is true
                && gridRow.Tag is PasteDraftRow { Dto: not null } draft)
            {
                selected.Add(draft.Dto);
            }
        }

        if (selected.Count == 0)
        {
            return;
        }

        Result = selected;
        DialogResult = DialogResult.OK;
    }
}
