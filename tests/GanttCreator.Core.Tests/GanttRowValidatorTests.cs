using System.Globalization;

namespace GanttCreator.Core.Tests;

public partial class GanttRowValidatorTests
{
    private static int s_nextId;

    private static string NewId() => $"G-{Interlocked.Increment(ref s_nextId):x32}";

    private static string NewLaneId() => NewId();

    private const string AutoId = "\0auto";

    private static GanttRowDto ValidSpan(
        int rowNumber = 2,
        string? typeText = "As-Planned Activity",
        string? id = AutoId,
        string? laneId = AutoId,
        int? stackIndex = 0,
        DateOnly? start = null,
        DateOnly? finish = null,
        string? description = "Build frame",
        string? parentId = null,
        string? styleKey = null,
        string? labelPositionText = null,
        string? fillColourText = null,
        string? strokeColourText = null,
        bool? visible = true,
        string? sortOrder = null,
        string? dateLabelPositionText = null
    ) =>
        new(
            rowNumber,
            id == AutoId ? NewId() : id,
            laneId == AutoId ? NewLaneId() : laneId,
            stackIndex,
            typeText,
            description,
            start ?? new DateOnly(2026, 9, 1),
            finish ?? new DateOnly(2026, 9, 5),
            parentId,
            styleKey,
            labelPositionText,
            fillColourText,
            strokeColourText,
            visible,
            sortOrder,
            dateLabelPositionText
        );

    /// <summary>
    /// The worksheet's Duration text reaches the event, so the editable copy's panel can
    /// reproduce the value Refresh wrote instead of leaving the cell blank.
    /// </summary>
    [Fact]
    public void The_duration_cell_text_reaches_the_validated_event()
    {
        GanttRowId id = GanttRowId.New();
        GanttRowId lane = GanttRowId.New();
        var row = new GanttRowDto(
            2,
            GanttCells.Value(id.Value),
            GanttCells.Value(lane.Value),
            GanttCells.Value<int?>(0),
            GanttCells.Value("As-Planned Activity"),
            GanttCells.Value("work"),
            GanttCells.Value<DateOnly?>(new DateOnly(2026, 1, 5)),
            GanttCells.Value<DateOnly?>(new DateOnly(2026, 1, 9)),
            GanttCells.Value("12"),
            GanttCells.Empty<string>(),
            GanttCells.Value<int?>(null),
            GanttCells.Empty<string>(),
            GanttCells.Empty<string>(),
            GanttCells.Empty<string>(),
            GanttCells.Empty<string>(),
            GanttCells.Empty<string>(),
            GanttCells.Value<bool?>(true),
            GanttCells.Empty<string>());

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        GanttEvent atEvent = Assert.Single(outcome.Events);
        Assert.Equal("12", atEvent.DurationText);
    }

    /// <summary>
    /// The single message carried by the issue with <paramref name="code"/>.
    /// </summary>
    /// <remarks>
    /// The warnings panel renders <see cref="GanttValidationIssue.Message"/>
    /// verbatim (R5.8), so the text is part of the product contract, not a
    /// debugging convenience. Mutation testing measured 59 of
    /// <c>GanttRowValidator</c>'s 117 open mutants as message-string mutants
    /// (the interpolated text replaced by <c>""</c>), and before these
    /// assertions the test file contained exactly one <c>Message</c>
    /// assertion in 2,000 lines. Asserting the code alone cannot notice a
    /// blanked explanation.
    /// </remarks>
    private static string MessageFor(GanttValidationOutcome outcome, string code) =>
        Assert.Single(outcome.Issues, issue => issue.Code == code).Message;

    [Fact]
    public void Validate_rejects_null_input_without_swallowing_programmer_error() =>
        _ = Assert.Throws<ArgumentNullException>(() => GanttRowValidator.Validate(null!));

    [Fact]
    public void Valid_span_row_maps_to_event_with_defaults()
    {
        var id = NewId();
        var lane = NewLaneId();
        GanttRowDto row = ValidSpan(id: id, laneId: lane);

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.True(outcome.IsValid);
        Assert.Empty(outcome.Issues);
        GanttEvent @event = Assert.Single(outcome.Events);
        Assert.Equal(2, @event.RowNumber);
        Assert.Equal(id, @event.Id.Value);
        Assert.Equal(lane, @event.LaneId!.Value);
        Assert.Equal(0, @event.StackIndex);
        Assert.Equal(GanttEntityType.AsPlannedActivity, @event.Type);
        Assert.Equal("Build frame", @event.Description);
        Assert.Equal(new DateOnly(2026, 9, 1), @event.Start);
        Assert.Equal(new DateOnly(2026, 9, 5), @event.Finish);
        Assert.True(@event.Visible);
    }

    [Fact]
    public void A_date_label_position_allowed_for_the_type_is_accepted_and_carried_to_the_event()
    {
        // R5.14 positive pin: a span admits Finish, so the choice is
        // valid and the validated event carries it -- the scene reads
        // it to plan only the finish date label.
        GanttRowDto row = ValidSpan(
            typeText: "As-Planned Activity",
            dateLabelPositionText: nameof(GanttDateLabelPosition.Finish));

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.True(outcome.IsValid);
        Assert.Empty(outcome.Issues);
        GanttEvent @event = Assert.Single(outcome.Events);
        Assert.Equal(GanttDateLabelPosition.Finish, @event.DateLabelPosition);
    }

    [Theory]
    [InlineData("As-Planned Activity", true)]
    [InlineData("As-Planned Milestone", false)]
    [InlineData("Delineator", false)]
    public void A_none_date_label_position_is_accepted_and_carried_to_the_event(
        string typeText, bool isSpan)
    {
        // R5.14 D5 (second owner ruling 2026-10-14): None names
        // no date labels, so every dated type admits it and the
        // validated event carries it -- the scene then plans no
        // date labels for the row. Only a span supplies the
        // lane/stack/finish cells its type reads (the all-16-types
        // construction pattern), so the row has no other findings.
        GanttRowDto row = isSpan
            ? ValidSpan(
                typeText: typeText,
                dateLabelPositionText: nameof(GanttDateLabelPosition.None))
            : new(
                2,
                NewId(),
                null,
                null,
                typeText,
                "Build frame",
                new DateOnly(2026, 9, 1),
                null,
                null,
                typeText == "Delineator" ? "DefaultDelineator" : null,
                null,
                null,
                null,
                true,
                null,
                nameof(GanttDateLabelPosition.None));

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.True(outcome.IsValid);
        Assert.Empty(outcome.Issues);
        GanttEvent @event = Assert.Single(outcome.Events);
        // Owner ruling 2026-10-14: a delineator's cell names a
        // date-label POSITION (None hides the date label), while
        // every other dated type's cell names a which-date choice.
        if (typeText == "Delineator")
        {
            Assert.Null(@event.DateLabelPosition);
            Assert.Equal(GanttLabelPosition.None, @event.DateLabelPlacement);
        }
        else
        {
            Assert.Equal(GanttDateLabelPosition.None, @event.DateLabelPosition);
            Assert.Null(@event.DateLabelPlacement);
        }
    }

    [Fact]
    public void A_blank_date_label_position_resolves_to_auto_and_carries_no_choice()
    {
        // R5.14 positive pin: blank is Auto (both date labels), so a row
        // with no explicit choice stays valid and the event carries no
        // choice, which the scene reads as "both" -- the pre-R5.14
        // behaviour every existing row relies on.
        GanttRowDto row = ValidSpan(typeText: "As-Planned Activity");

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.True(outcome.IsValid);
        Assert.Empty(outcome.Issues);
        GanttEvent @event = Assert.Single(outcome.Events);
        Assert.Null(@event.DateLabelPosition);
    }

    [Fact]
    public void An_unknown_date_label_position_is_reported_and_never_coerced()
    {
        // Mirrors the LabelPosition precedent: an unparseable name is
        // REPORTED, never defaulted to a neighbouring choice. "PlotCentre"
        // is a splitter LabelPosition that is not a DateLabelPosition, so
        // this also pins that the two enumerations are distinct.
        GanttRowDto row = ValidSpan(
            typeText: "As-Planned Activity",
            dateLabelPositionText: "PlotCentre");

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.False(outcome.IsValid);
        Assert.Contains(
            outcome.Issues,
            issue => issue.Field == "DateLabelPosition"
                && issue.Code == GanttValidationCodes.UnknownDateLabelPosition);
    }

    [Fact]
    public void A_both_choice_is_accepted_for_a_span_and_refused_for_a_start_only_type()
    {
        // R5.18m (owner ruling 2026-11-13): Both is the explicit both-dates
        // choice, so a span may name it. A milestone reads no finish date, so
        // the capability set excludes Both and the refusal is the shared one.
        GanttValidationOutcome span = GanttRowValidator.Validate(
        [
            ValidSpan(typeText: "As-Planned Activity", dateLabelPositionText: "Both"),
        ]);

        Assert.True(span.IsValid);
        Assert.Equal(GanttDateLabelPosition.Both, Assert.Single(span.Events).DateLabelPosition);

        GanttValidationOutcome milestone = GanttRowValidator.Validate(
        [
            ValidSpan(typeText: "As-Planned Milestone", dateLabelPositionText: "Both"),
        ]);

        Assert.False(milestone.IsValid);
        Assert.Contains(
            milestone.Issues,
            issue => issue.Field == "DateLabelPosition"
                && issue.Code == GanttValidationCodes.DateLabelNotAllowedForType);
    }

    [Fact]
    public void A_date_label_position_not_allowed_for_the_type_is_reported()
    {
        // A milestone reads only Start (its Finish is null), so Finish is
        // outside its date-mode-derived capability set (R5.14 D4).
        GanttRowDto row = ValidSpan(
            typeText: "As-Planned Milestone",
            dateLabelPositionText: nameof(GanttDateLabelPosition.Finish));

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.False(outcome.IsValid);
        Assert.Contains(
            outcome.Issues,
            issue => issue.Field == "DateLabelPosition"
                && issue.Code == GanttValidationCodes.DateLabelNotAllowedForType);
    }

    [Fact]
    public void A_delineator_date_label_position_is_accepted_and_carried_to_the_event()
    {
        // Owner ruling 2026-10-14 (positive test for the
        // positionable vocabulary): a delineator's cell names a
        // corner from the description label's set, the row is
        // valid, and the event carries the placement — not a
        // which-date choice, which the delineator's empty
        // which-date set forbids.
        GanttRowDto row = new(
            2,
            NewId(),
            null,
            null,
            "Delineator",
            "Gate",
            new DateOnly(2026, 9, 1),
            null,
            null,
            "DefaultDelineator",
            null,
            null,
            null,
            true,
            null,
            nameof(GanttLabelPosition.TopLeft));

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.True(outcome.IsValid);
        Assert.Empty(outcome.Issues);
        GanttEvent @event = Assert.Single(outcome.Events);
        Assert.Null(@event.DateLabelPosition);
        Assert.Equal(GanttLabelPosition.TopLeft, @event.DateLabelPlacement);
    }

    [Fact]
    public void A_delineator_date_label_position_parses_the_position_vocabulary()
    {
        // The vocabulary split, pinned from the bad side: "Start"
        // is a which-date choice, not a corner, so a delineator
        // cell carrying it is an unknown date-label position —
        // reported, never coerced to a neighbouring corner.
        GanttRowDto row = new(
            2,
            NewId(),
            null,
            null,
            "Delineator",
            "Gate",
            new DateOnly(2026, 9, 1),
            null,
            null,
            null,
            null,
            null,
            null,
            true,
            null,
            nameof(GanttDateLabelPosition.Start));

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.False(outcome.IsValid);
        Assert.Contains(
            outcome.Issues,
            issue => issue.Field == "DateLabelPosition"
                && issue.Code == GanttValidationCodes.UnknownDateLabelPosition);
    }

    [Fact]
    public void A_delineator_date_label_position_outside_the_corner_set_is_reported()
    {
        // "Inside" is a description-label position but not one of
        // the six corners the positionable date-label set names,
        // so the type-only capability set (D4) refuses it.
        GanttRowDto row = new(
            2,
            NewId(),
            null,
            null,
            "Delineator",
            "Gate",
            new DateOnly(2026, 9, 1),
            null,
            null,
            null,
            null,
            null,
            null,
            true,
            null,
            nameof(GanttLabelPosition.Inside));

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.False(outcome.IsValid);
        Assert.Contains(
            outcome.Issues,
            issue => issue.Field == "DateLabelPosition"
                && issue.Code == GanttValidationCodes.DateLabelNotAllowedForType);
    }

    [Fact]
    public void A_date_label_position_on_a_non_delineator_does_not_parse_as_a_position()
    {
        // The mirror of the vocabulary split: a which-date type's
        // cell carrying a corner name is an unknown date-label
        // position, because its cell parses as a which-date choice.
        GanttRowDto row = ValidSpan(
            typeText: "As-Planned Activity",
            dateLabelPositionText: nameof(GanttLabelPosition.TopLeft));

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.False(outcome.IsValid);
        Assert.Contains(
            outcome.Issues,
            issue => issue.Field == "DateLabelPosition"
                && issue.Code == GanttValidationCodes.UnknownDateLabelPosition);
    }

    [Fact]
    public void A_none_date_label_position_is_refused_for_a_dateless_type()
    {
        // R5.14 D5 (second owner ruling): None is a date-label
        // choice, so the type-only capability set (D4) still
        // governs it -- a dateless type names no choice at all.
        // The row supplies no dates or lane cells, so the
        // DateLabelPosition finding is the row's only one.
        GanttRowDto row = ValidSpan(
            typeText: "Splitter",
            laneId: null,
            stackIndex: null,
            start: null,
            finish: null,
            dateLabelPositionText: nameof(GanttDateLabelPosition.None));

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.False(outcome.IsValid);
        Assert.Contains(
            outcome.Issues,
            issue => issue.Field == "DateLabelPosition"
                && issue.Code == GanttValidationCodes.DateLabelNotAllowedForType);
    }

    [Theory]
    [InlineData("Splitter")]
    [InlineData("Spacer")]
    [InlineData("As-Built Activity")]
    [InlineData("As-Planned Activity")]
    [InlineData("Baseline Activity")]
    [InlineData("Critical Interval")]
    [InlineData("Delay Event")]
    [InlineData("As-Built Procurement")]
    [InlineData("As-Planned Procurement")]
    [InlineData("Baseline Procurement")]
    [InlineData("Custom Activity")]
    [InlineData("As-Built Milestone")]
    [InlineData("As-Planned Milestone")]
    [InlineData("Baseline Milestone")]
    [InlineData("Critical Milestone")]
    [InlineData("Delineator")]
    public void All_16_catalogue_types_validate_when_required_fields_present(string typeText)
    {
        GanttEntityType type = EntityTypeCatalog.GetDefinition(typeText)!.Type;
        EntityTypeDefinition definition = EntityTypeCatalog.GetDefinition(type)!;
        var id = NewId();
        var lane = definition.Kind == EntityKind.Span && type != GanttEntityType.CriticalInterval ? NewLaneId() : null;
        var stack = definition.Kind == EntityKind.Span && type != GanttEntityType.CriticalInterval ? (int?)0 : null;

        DateOnly? start = definition.DateMode == EntityDateMode.None ? null : new DateOnly(2026, 9, 1);
        DateOnly? finish = definition.DateMode == EntityDateMode.StartFinish ? new DateOnly(2026, 9, 5) : null;
        string? parentId = null;
        var styleKey = type == GanttEntityType.CustomActivity ? "MyStyle"
            : type == GanttEntityType.Delineator ? "DefaultDelineator" : null;

        if (type == GanttEntityType.CriticalInterval)
        {
            var parentIdText = NewId();
            GanttRowDto parent = ValidSpan(rowNumber: 1, typeText: "As-Planned Activity", id: parentIdText);
            var child = new GanttRowDto(
                2,
                NewId(),
                null,
                0,
                typeText,
                "Critical part",
                new DateOnly(2026, 9, 2),
                new DateOnly(2026, 9, 3),
                parentIdText,
                null,
                null,
                null,
                null,
                true,
                null
            );
            GanttValidationOutcome batch = GanttRowValidator.Validate([parent, child]);
            Assert.True(batch.IsValid);
            Assert.Equal(2, batch.Events.Count);
            return;
        }

        var row = new GanttRowDto(2, id, lane, stack, typeText, null, start, finish, parentId, styleKey, null, null, null, null, null);
        // Milestones carry no lane/stack here (optional); spans carry both.
        if (definition.Kind == EntityKind.Milestone)
        {
            row = row with { LaneIdCell = GanttCells.Empty<string>(), StackIndexCell = GanttCells.Empty<int?>() };
        }

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.True(outcome.IsValid);
        Assert.Empty(outcome.Issues);
        GanttEvent @event = Assert.Single(outcome.Events);
        Assert.Equal(type, @event.Type);
        Assert.True(@event.Visible);
        Assert.Null(@event.Description);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("   ")]
    [InlineData("G-SHORT")]
    [InlineData("X-0123456789abcdef0123456789abcdef")]
    [InlineData("G-0123456789ABCDEF0123456789ABCDEF")]
    public void Malformed_id_is_a_blocking_error(string? id)
    {
        GanttRowDto row = ValidSpan(id: id);

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.False(outcome.IsValid);
        Assert.Empty(outcome.Events);
        Assert.Contains(
            outcome.Issues,
            i => i.Field == "Id" && i.Code == GanttValidationCodes.IdMissingOrMalformed && i.Severity == GanttValidationSeverity.Error
        );
    }

    [Fact]
    public void Duplicate_id_keeps_first_canonical_and_errors_later_rows()
    {
        var shared = NewId();
        GanttRowDto first = ValidSpan(rowNumber: 2, id: shared);
        GanttRowDto second = ValidSpan(rowNumber: 3, id: shared);

        GanttValidationOutcome outcome = GanttRowValidator.Validate([first, second]);

        Assert.False(outcome.IsValid);
        GanttEvent single = Assert.Single(outcome.Events);
        Assert.Equal(2, single.RowNumber);
        GanttValidationIssue issue = Assert.Single(outcome.Issues, i => i.Code == GanttValidationCodes.DuplicateId);
        Assert.Equal(3, issue.RowNumber);
        Assert.Equal(GanttValidationSeverity.Error, issue.Severity);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("Widget")]
    [InlineData("as-planned activity")]
    public void Unknown_type_is_a_blocking_error(string? typeText)
    {
        GanttRowDto row = ValidSpan(typeText: typeText);

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.False(outcome.IsValid);
        Assert.Contains(outcome.Issues, i => i.Field == "Type" && i.Code == GanttValidationCodes.UnknownType);
    }

    [Fact]
    public void Span_missing_start_is_a_blocking_error()
    {
        GanttRowDto row = ValidSpan() with { StartCell = GanttCells.Empty<DateOnly?>() };

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.False(outcome.IsValid);
        Assert.Contains(outcome.Issues, i => i.Code == GanttValidationCodes.StartRequired);
    }

    [Fact]
    public void Span_missing_finish_is_a_blocking_error()
    {
        GanttRowDto row = ValidSpan() with { FinishCell = GanttCells.Empty<DateOnly?>() };

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.False(outcome.IsValid);
        Assert.Contains(outcome.Issues, i => i.Code == GanttValidationCodes.FinishRequired);
    }

    [Fact]
    public void Span_start_after_finish_is_a_blocking_error()
    {
        GanttRowDto row = ValidSpan(start: new DateOnly(2026, 9, 5), finish: new DateOnly(2026, 9, 1));

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.False(outcome.IsValid);
        Assert.Contains(outcome.Issues, i => i.Code == GanttValidationCodes.StartAfterFinish);
    }

    [Fact]
    public void One_day_span_with_equal_dates_is_valid()
    {
        var day = new DateOnly(2024, 2, 29);
        GanttRowDto row = ValidSpan(start: day, finish: day);

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.True(outcome.IsValid);
    }

    [Fact]
    public void Milestone_missing_start_is_a_blocking_error()
    {
        var row = new GanttRowDto(
            2,
            NewId(),
            null,
            null,
            "As-Built Milestone",
            "Pour",
            null,
            null,
            null,
            null,
            null,
            null,
            null,
            true,
            null
        );

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.False(outcome.IsValid);
        Assert.Contains(outcome.Issues, i => i.Code == GanttValidationCodes.StartRequiredForPoint);
    }

    [Fact]
    public void Milestone_finish_is_warned_and_ignored_for_geometry()
    {
        var row = new GanttRowDto(
            2,
            NewId(),
            null,
            null,
            "As-Built Milestone",
            "Pour",
            new DateOnly(2026, 9, 1),
            new DateOnly(2026, 9, 9),
            null,
            null,
            null,
            null,
            null,
            true,
            null
        );

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.True(outcome.IsValid);
        Assert.Contains(
            outcome.Issues,
            i => i.Field == "Finish" && i.Code == GanttValidationCodes.NotUsedByType && i.Severity == GanttValidationSeverity.Warning
        );
        Assert.Null(Assert.Single(outcome.Events).Finish);
    }

    [Fact]
    public void Delineator_lane_and_stack_are_warned_and_cleared()
    {
        var row = new GanttRowDto(
            2,
            NewId(),
            NewLaneId(),
            1,
            "Delineator",
            null,
            new DateOnly(2026, 9, 1),
            null,
            null,
            "DefaultDelineator",
            null,
            null,
            null,
            true,
            null
        );

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.True(outcome.IsValid);
        Assert.Contains(outcome.Issues, i => i.Field == "LaneId" && i.Code == GanttValidationCodes.NotUsedByType);
        Assert.Contains(outcome.Issues, i => i.Field == "StackIndex" && i.Code == GanttValidationCodes.NotUsedByType);
        GanttEvent @event = Assert.Single(outcome.Events);
        Assert.Null(@event.LaneId);
        Assert.Null(@event.StackIndex);
    }

    [Theory]
    [InlineData("Splitter")]
    [InlineData("Spacer")]
    public void Splitter_and_spacer_dates_are_warned_and_cleared(string typeText)
    {
        var row = new GanttRowDto(
            2,
            NewId(),
            NewLaneId(),
            0,
            typeText,
            "Section",
            new DateOnly(2026, 9, 1),
            new DateOnly(2026, 9, 2),
            null,
            null,
            null,
            null,
            null,
            true,
            null
        );

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.True(outcome.IsValid);
        Assert.Contains(outcome.Issues, i => i.Field == "Start" && i.Code == GanttValidationCodes.NotUsedByType);
        Assert.Contains(outcome.Issues, i => i.Field == "Finish" && i.Code == GanttValidationCodes.NotUsedByType);
    }

    [Fact]
    public void A_zero_sort_order_is_valid_and_kept()
    {
        // The rule is "blank or a non-negative integer", so zero is the first
        // legitimate position. A `<= 0` mutant would reject a valid row.
        GanttValidationOutcome outcome = GanttRowValidator.Validate([ValidSpan(sortOrder: "0")]);

        Assert.True(outcome.IsValid);
        Assert.Equal(0, Assert.Single(outcome.Events).SortOrder);
    }

    [Fact]
    public void A_zero_sibling_order_is_valid()
    {
        // Same rule for the engine-maintained SiblingOrder: zero means "first
        // sibling", which the mutation gate must not turn into an error.
        GanttRowDto row = ValidSpan() with { SiblingOrderCell = GanttCells.Value<int?>(0) };

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.True(outcome.IsValid);
        _ = Assert.Single(outcome.Events);
    }

    [Theory]
    [InlineData("#9aA000")]
    [InlineData("#000009")]
    [InlineData("#00000a")]
    [InlineData("#00000A")]
    public void A_hex_colour_accepts_the_digit_and_letter_boundaries(string supplied)
    {
        // IsHexColour accepts 0-9, a-f and A-F, and it reads the raw cell text
        // before the normaliser upper-cases it, so all three ranges are live at
        // their boundary characters.
        GanttValidationOutcome outcome = GanttRowValidator.Validate([ValidSpan(fillColourText: supplied)]);

        Assert.True(outcome.IsValid);
        _ = Assert.Single(outcome.Events);
    }

    /// <summary>
    /// A blank <c>LaneId</c> is the normal state of a user-authored row and must not
    /// be a blocking error.
    /// </summary>
    /// <remarks>
    /// This test previously asserted the opposite. <c>LaneId</c> is
    /// <c>EngineHidden</c> (ADR-0029 D8) and <c>GanttRowDefaults</c> scaffolds it
    /// blank, so requiring it made every Add-Row activity fail validation with a
    /// blocking error on a cell the user cannot see or edit -- found during live F5
    /// testing, where the Refresh was refused outright. ADR-0012 and R4.7B already
    /// made the cell optional: the render lane is derived in Core by
    /// <c>ProjectionResolver</c>, and <c>LaneOrdering.LaneKey</c> returns a
    /// row-scoped key when it is null. A blank cell must therefore reach
    /// <see cref="GanttValidationOutcome.Events"/> as a null <c>LaneId</c> -- not
    /// merely stop being reported, because a silent drop would be the same class of
    /// defect as the refusal.
    /// </remarks>
    [Fact]
    public void Span_missing_lane_is_valid_and_yields_a_null_lane()
    {
        GanttRowDto row = ValidSpan() with { LaneIdCell = GanttCells.Empty<string>() };

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.True(outcome.IsValid);
        Assert.DoesNotContain(outcome.Issues, i => i.Field == "LaneId");
        Assert.Null(Assert.Single(outcome.Events).LaneId);
    }

    [Fact]
    public void Malformed_lane_is_a_blocking_error()
    {
        GanttRowDto row = ValidSpan(laneId: "NOT-AN-ID");

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.False(outcome.IsValid);
        Assert.Contains(outcome.Issues, i => i.Field == "LaneId" && i.Code == GanttValidationCodes.LaneIdMissingOrMalformed);
    }

    /// <summary>
    /// A blank <c>StackIndex</c> is valid, for the same reason a blank
    /// <c>LaneId</c> is: the cell is engine-owned compatibility data that ADR-0012
    /// explicitly made untrusted and unrequired.
    /// </summary>
    /// <remarks>
    /// This test previously asserted the opposite and was the second half of the live
    /// F5 refusal. <c>LaneLayoutBuilder</c> derives the effective stack from
    /// deterministic row/parent-child position, so the blank cell is correct rather
    /// than missing, and the derived value reaches the layout as
    /// <c>LaneEventInput.EffectiveStackIndex == null</c>.
    /// </remarks>
    [Fact]
    public void Span_missing_stack_is_valid_and_yields_a_null_stack()
    {
        GanttRowDto row = ValidSpan(stackIndex: null);

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.True(outcome.IsValid);
        Assert.DoesNotContain(outcome.Issues, i => i.Field == "StackIndex");
        Assert.Null(Assert.Single(outcome.Events).StackIndex);
    }

    /// <summary>
    /// A supplied NEGATIVE <c>StackIndex</c> is still a blocking error. The cell
    /// became optional, not unvalidated, and this is the positive test that keeps
    /// <see cref="GanttValidationCodes.StackIndexNegative"/> reachable.
    /// </summary>
    /// <remarks>
    /// No test exercised this branch before. With the requirement removed,
    /// <c>StackIndexNegative</c> is the only remaining stack-index fault, so without
    /// this case the code would be dead and the removal above unprovable.
    /// </remarks>
    [Fact]
    public void Negative_stack_is_a_blocking_error()
    {
        GanttRowDto row = ValidSpan(stackIndex: -1);

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.False(outcome.IsValid);
        Assert.Contains(
            outcome.Issues,
            i => i.Field == "StackIndex"
                && i.Code == GanttValidationCodes.StackIndexNegative
                && i.Severity == GanttValidationSeverity.Error);
    }

    /// <summary>
    /// The exact live scenario: a row as <c>GanttRowDefaults.Build</c> scaffolds it --
    /// <c>Id</c>, <c>Type</c> and <c>StyleKey</c> populated, every engine column
    /// blank -- becomes valid once the user supplies the authoring dates.
    /// </summary>
    /// <remarks>
    /// This is the F5 regression test. The refusal was only reproducible through a
    /// real Add Row, because the defect is the interaction between two contracts:
    /// <c>GanttRowDefaults</c> deliberately leaves <c>LaneId</c>/<c>StackIndex</c>
    /// blank, and the validator demanded both. Constructing the DTO directly is what
    /// makes it a fast unit test rather than an Office-only one; the values are the
    /// ones the builder writes, placed by column name.
    /// </remarks>
    [Fact]
    public void A_scaffolded_add_row_with_dates_is_valid()
    {
        // GanttRowDefaults.Build writes exactly these three columns for an
        // As-Planned Activity. Every other engine column is blank.
        GanttRowDto scaffolded = new(
            2,
            NewId(),
            null,
            null,
            "As-Planned Activity",
            null,
            new DateOnly(2026, 9, 1),
            new DateOnly(2026, 9, 5),
            null,
            "AsPlannedActivity",
            null,
            null,
            null,
            null,
            null);

        GanttValidationOutcome outcome = GanttRowValidator.Validate([scaffolded]);

        Assert.True(
            outcome.IsValid,
            "Unexpected errors: " + string.Join(
                " | ",
                outcome.Issues
                    .Where(issue => issue.Severity == GanttValidationSeverity.Error)
                    .Select(issue => $"{issue.RowNumber} {issue.Field}/{issue.Code}")));
        Assert.Empty(outcome.Issues);
        Assert.Single(outcome.Events);
    }

    /// <summary>
    /// A blank row between two valid rows is SKIPPED, not an error: it produces no
    /// issue, no event, and the valid rows keep their own worksheet row numbers so
    /// the chart can render an intentional gap in its place (R5.11 alignment).
    /// </summary>
    /// <remarks>
    /// The blank row is judged by <c>IsSemanticallyEmptyRow</c> (all four authoring
    /// cells absent). If it were treated as an error the whole refresh would lose
    /// the valid rows around it; if it were given an event it would plot at the
    /// wrong row. Both failure modes are what this test discriminates.
    /// </remarks>
    [Fact]
    public void A_blank_row_between_valid_rows_is_skipped_and_keeps_its_place()
    {
        GanttRowDto first = new(
            1, NewId(), null, null, "As-Planned Activity", "first",
            new DateOnly(2026, 9, 1), new DateOnly(2026, 9, 5),
            null, "AsPlannedActivity", null, null, null, null, null);
        GanttRowDto blank = new(
            2, null, null, null, null, null, null, null, null, null, null, null, null, null, null);
        GanttRowDto third = new(
            3, NewId(), null, null, "As-Planned Activity", "third",
            new DateOnly(2026, 9, 2), new DateOnly(2026, 9, 6),
            null, "AsPlannedActivity", null, null, null, null, null);

        GanttValidationOutcome outcome = GanttRowValidator.Validate([first, blank, third]);

        Assert.True(outcome.IsValid);
        Assert.Empty(outcome.Issues);
        Assert.Equal(2, outcome.Events.Count);
        Assert.Equal([1, 3], outcome.Events.Select(evt => evt.RowNumber));
    }

    /// <summary>
    /// A Critical Interval with a blank <c>ParentId</c> is a valid TOP-LEVEL row, not
    /// a blocking error.
    /// </summary>
    /// <remarks>
    /// This test previously asserted the opposite -- that a parentless interval was
    /// refused with <c>ParentMissingOrMalformed</c>. That requirement contradicted
    /// <c>EntityHierarchyCatalog</c>, which lists <c>CriticalInterval</c> among the
    /// types that may own children precisely so a level-1 interval can own a level-2
    /// child, and contradicted <c>EntityProjection</c>, which resolves such a child's
    /// render lane. With the requirement in place the catalogue's entry and the
    /// projection's top-level boundary were both unreachable: no such hierarchy could
    /// ever validate. The depth rule is now the single authority on what an interval
    /// may parent, and it is pinned by
    /// <c>GanttHierarchyLimitsTests.A_top_level_critical_interval_may_own_a_child</c>
    /// and <c>A_nested_critical_interval_cannot_own_a_child</c>.
    /// </remarks>
    [Fact]
    public void A_critical_interval_without_a_parent_is_a_valid_top_level_row()
    {
        var row = new GanttRowDto(
            2,
            NewId(),
            NewLaneId(),
            0,
            "Critical Interval",
            "Critical part",
            new DateOnly(2026, 9, 2),
            new DateOnly(2026, 9, 3),
            null,
            null,
            null,
            null,
            null,
            true,
            null
        );

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.True(outcome.IsValid);
        Assert.DoesNotContain(outcome.Issues, i => i.Code == GanttValidationCodes.ParentMissingOrMalformed);

        // And it must reach Events as a real event, not merely stop being an error:
        // a silent drop would be the same class of defect as a silent refusal.
        GanttEvent resolved = Assert.Single(outcome.Events);
        Assert.Equal(GanttEntityType.CriticalInterval, resolved.Type);
        Assert.Null(resolved.ParentId);
    }

    /// <summary>
    /// The validator-side companion to the row above: a MALFORMED <c>ParentId</c> is
    /// still a blocking error for a Critical Interval. Blank is now legal, so this
    /// case is what keeps <c>ParentMissingOrMalformed</c> reachable at all --
    /// without it the code would be dead and the positive test would pass vacuously.
    /// </summary>
    [Fact]
    public void A_critical_interval_with_a_malformed_parent_is_a_blocking_error()
    {
        var row = new GanttRowDto(
            2,
            NewId(),
            NewLaneId(),
            0,
            "Critical Interval",
            "Critical part",
            new DateOnly(2026, 9, 2),
            new DateOnly(2026, 9, 3),
            "not-a-row-id",
            null,
            null,
            null,
            null,
            true,
            null
        );

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.False(outcome.IsValid);
        Assert.Contains(outcome.Issues, i => i.Code == GanttValidationCodes.ParentMissingOrMalformed);
    }

    [Fact]
    public void Critical_interval_with_duplicate_parent_is_reported_as_ambiguous()
    {
        var parentId = NewId();
        GanttRowDto firstParent = ValidSpan(rowNumber: 2, id: parentId);
        GanttRowDto secondParent = ValidSpan(rowNumber: 3, id: parentId);
        GanttRowDto child = ValidSpan(
            rowNumber: 4,
            typeText: "Critical Interval",
            id: NewId(),
            parentId: parentId);

        GanttValidationOutcome outcome = GanttRowValidator.Validate([firstParent, secondParent, child]);

        Assert.False(outcome.IsValid);
        Assert.Contains(outcome.Issues, issue =>
            issue.RowNumber == 4
            && issue.Code == GanttValidationCodes.ParentAmbiguous);
    }

    [Fact]
    public void Critical_interval_with_duplicate_parent_is_reported_as_ambiguous_not_as_a_cycle()
    {
        // The parent Id is duplicated, so the reference cannot be resolved to one
        // row. Claiming a cycle through that edge would replace the accurate
        // ambiguity finding with a diagnosis the data does not support.
        string duplicatedId = NewId();
        string childId = NewId();
        GanttValidationOutcome outcome = GanttRowValidator.Validate([
            CriticalIntervalRow(2, duplicatedId, childId),
            ValidSpan(rowNumber: 3, id: duplicatedId),
            CriticalIntervalRow(4, childId, duplicatedId),
        ]);

        Assert.False(outcome.IsValid);
        Assert.Contains(outcome.Issues, issue =>
            issue.RowNumber == 4
            && issue.Code == GanttValidationCodes.ParentAmbiguous);
        Assert.DoesNotContain(outcome.Issues, issue => issue.Code == GanttValidationCodes.ParentCycle);
    }

    [Fact]
    public void Critical_interval_with_unknown_parent_is_a_blocking_error()
    {
        var row = new GanttRowDto(
            2,
            NewId(),
            NewLaneId(),
            0,
            "Critical Interval",
            "Critical part",
            new DateOnly(2026, 9, 2),
            new DateOnly(2026, 9, 3),
            NewId(),
            null,
            null,
            null,
            null,
            true,
            null
        );

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.False(outcome.IsValid);
        Assert.Contains(outcome.Issues, i => i.Code == GanttValidationCodes.ParentUnknown);
    }

    [Fact]
    public void Critical_interval_with_non_span_parent_is_a_blocking_error()
    {
        var milestoneId = NewId();
        var milestone = new GanttRowDto(
            2,
            milestoneId,
            null,
            null,
            "As-Built Milestone",
            "Pour",
            new DateOnly(2026, 9, 1),
            null,
            null,
            null,
            null,
            null,
            null,
            true,
            null
        );
        var child = new GanttRowDto(
            3,
            NewId(),
            NewLaneId(),
            0,
            "Critical Interval",
            "Part",
            new DateOnly(2026, 9, 1),
            new DateOnly(2026, 9, 1),
            milestoneId,
            null,
            null,
            null,
            null,
            true,
            null
        );

        GanttValidationOutcome outcome = GanttRowValidator.Validate([milestone, child]);

        Assert.False(outcome.IsValid);
        Assert.Contains(outcome.Issues, i => i.RowNumber == 3 && i.Code == GanttValidationCodes.ParentNotSpan);
    }

    [Fact]
    public void Parent_on_a_child_capable_span_is_resolved_not_ignored()
    {
        // R4.7A D9 replaced this test's contract. A `ParentId` on an
        // As-Planned Activity used to be a NotUsedByType warning, because only a
        // Critical Interval could carry one. ParentId is now authoritative for
        // general hierarchy, so this row is a real child whose parent does not
        // exist -- which is a blocking error, not a warning. The superseded
        // NotUsedByType case is still covered for structural types by
        // `Parent_on_a_structural_type_is_a_not_used_warning`.
        GanttRowDto row = ValidSpan(parentId: NewId());

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.False(outcome.IsValid);
        Assert.Contains(outcome.Issues, i => i.Field == "ParentId" && i.Severity == GanttValidationSeverity.Error);
        Assert.DoesNotContain(outcome.Issues, i => i.Code == GanttValidationCodes.NotUsedByType);
    }

    [Fact]
    public void Child_capable_span_with_a_resolvable_parent_validates_as_a_child()
    {
        // The positive case for D9: an As-Planned Activity carrying a ParentId
        // that resolves to a real parent must be VALID and produce an event whose
        // ParentId is preserved. Without this, the widening would only be proven
        // by the absence of a warning, which a later change could reintroduce.
        string parentId = NewId();
        GanttRowDto parent = ValidSpan(rowNumber: 2, id: parentId, start: new DateOnly(2026, 1, 1), finish: new DateOnly(2026, 12, 31));
        GanttRowDto child = ValidSpan(rowNumber: 3, id: NewId(), parentId: parentId);

        GanttValidationOutcome outcome = GanttRowValidator.Validate([parent, child]);

        Assert.True(outcome.IsValid, "A resolved child must validate.");
        Assert.DoesNotContain(outcome.Issues, i => i.Field == "ParentId");

        GanttRowId childId = GanttRowId.Parse(child.Id);
        GanttEvent childEvent = Assert.Single(outcome.Events, e => e.Id == childId);
        Assert.Equal(parentId, childEvent.ParentId!.Value);
    }

    [Fact]
    public void Child_capable_span_with_a_blank_parent_is_top_level_and_valid()
    {
        // Blank ParentId on a child-capable type is the promoted state: after a
        // parent is deleted its children become top-level, so this must be valid
        // rather than reported as a missing required field.
        GanttRowDto row = ValidSpan(parentId: null);

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.True(outcome.IsValid);
        Assert.DoesNotContain(outcome.Issues, i => i.Field == "ParentId");
    }

    [Fact]
    public void Child_capable_span_with_a_malformed_parent_is_blocked()
    {
        GanttRowDto row = ValidSpan(parentId: "not-an-id");

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.False(outcome.IsValid);
        Assert.Contains(
            outcome.Issues,
            i => i.Field == "ParentId" && i.Code == GanttValidationCodes.ParentMissingOrMalformed && i.Severity == GanttValidationSeverity.Error);
    }

}
