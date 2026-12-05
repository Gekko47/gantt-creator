using System.Globalization;

namespace GanttCreator.Core.Tests;

public class GanttRowValidatorTests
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

    [Fact]
    public void Child_of_a_type_that_may_not_own_children_is_blocked()
    {
        // A milestone is child-capable but may not own children, so a child
        // naming a milestone parent is refused with ParentNotSpan. This is the
        // widened replacement for the old Span-only test, and it proves the
        // matrix -- not a hard-coded Span check -- is the authority.
        string parentId = NewId();
        GanttRowDto parent = ValidSpan(
            rowNumber: 2,
            id: parentId,
            typeText: "As-Planned Milestone",
            stackIndex: null,
            finish: new DateOnly(2026, 9, 5));
        GanttRowDto child = ValidSpan(rowNumber: 3, id: NewId(), parentId: parentId);

        GanttValidationOutcome outcome = GanttRowValidator.Validate([parent, child]);

        Assert.False(outcome.IsValid);
        Assert.Contains(outcome.Issues, i => i.RowNumber == 3 && i.Code == GanttValidationCodes.ParentNotSpan);
    }

    [Fact]
    public void Parent_on_a_standalone_type_is_a_not_used_warning()
    {
        // The D9 guarantee that nothing becomes silently permitted: a type the
        // matrix does not classify as child-capable still reports NotUsedByType
        // rather than being accepted as a child or blocked as an unresolvable one.
        // R5.3 D1 narrows the standalone set to Splitter/Spacer; Delineator is
        // child-only, so it is covered by the child-delineator tests instead.
        foreach (string typeText in new[] { "Splitter", "Spacer" })
        {
            GanttRowDto row = new(
                2,
                NewId(),
                null,
                null,
                typeText,
                "Section",
                new DateOnly(2026, 9, 1),
                new DateOnly(2026, 9, 5),
                NewId(),
                null,
                null,
                null,
                null,
                true,
                null
            );

            GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

            Assert.Contains(
                outcome.Issues,
                i => i.Field == "ParentId" && i.Code == GanttValidationCodes.NotUsedByType && i.Severity == GanttValidationSeverity.Warning);
        }
    }

    [Fact]
    public void Custom_activity_without_style_key_uses_the_type_default()
    {
        // Owner ruling 2026-12-05: a cleared style is not an error; the scene
        // resolves the type's default preset and the row keeps rendering.
        GanttRowDto row = ValidSpan(typeText: "Custom Activity", styleKey: null);

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.True(outcome.IsValid);
        GanttEvent @event = Assert.Single(outcome.Events);
        Assert.Null(@event.StyleKey);
    }

    [Fact]
    public void Custom_milestone_without_style_key_uses_the_type_default()
    {
        // Owner ruling 2026-12-05: Custom Milestone shares the same blank-key
        // fallback to its default preset.
        GanttRowDto row = ValidSpan(typeText: "Custom Milestone", styleKey: null);

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.True(outcome.IsValid);
        GanttEvent @event = Assert.Single(outcome.Events);
        Assert.Null(@event.StyleKey);
    }

    [Fact]
    public void A_blank_style_custom_activity_keeps_its_child_delineator()
    {
        // The reported symptom: clearing the parent's style must not block the
        // parent and cascade ParentInvalid onto its plot-global child.
        string parentId = NewId();
        GanttRowDto parent = ValidSpan(
            rowNumber: 2,
            id: parentId,
            typeText: "Custom Activity",
            styleKey: null);
        GanttRowDto child = ValidSpan(
            rowNumber: 3,
            id: NewId(),
            typeText: "Delineator",
            styleKey: null,
            parentId: parentId,
            start: new DateOnly(2026, 9, 3),
            finish: null);

        GanttValidationOutcome outcome = GanttRowValidator.Validate([parent, child]);

        Assert.True(outcome.IsValid, string.Join(", ", outcome.Issues.Select(i => i.Code)));
        Assert.Contains(outcome.Events, e => e.Type == GanttEntityType.CustomActivity);
        Assert.Contains(
            outcome.Events,
            e => e.Type == GanttEntityType.Delineator && e.ParentId?.Value == parentId);
    }

    [Fact]
    public void Custom_milestone_with_any_style_key_passes_without_capability_checks()
    {
        // A milestone row reads Start only, so it is constructed directly with
        // no finish and cleared lane/stack cells (the milestone-row shape).
        var row = new GanttRowDto(
            2, NewId(), NewLaneId(), null, "Custom Milestone", "Cap",
            new DateOnly(2026, 9, 1), null, null, "MyStyle",
            null, "#ff0000", "#00ff00", true, null)
        {
            LaneIdCell = GanttCells.Empty<string>(),
            StackIndexCell = GanttCells.Empty<int?>(),
        };

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.True(outcome.IsValid);
        Assert.Empty(outcome.Issues);
    }

    [Fact]
    public void Custom_activity_with_any_style_key_passes_without_capability_checks()
    {
        GanttRowDto row = ValidSpan(
            typeText: "Custom Activity",
            styleKey: "MyStyle",
            labelPositionText: "Inside",
            fillColourText: "#ff0000",
            strokeColourText: "#00ff00"
        );

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.True(outcome.IsValid);
        Assert.Empty(outcome.Issues);
    }

    [Fact]
    public void Custom_activity_with_registry_warns_about_unknown_style_key()
    {
        // R5.6a: a dangling style key is a WARNING, not a blocking error. The
        // key names a user-created style the user may have deleted, and the
        // engine heals the row to the type's code-owned default on the next
        // Refresh. Blocking would make the row unrenderable and leave the
        // sheet referencing a style that no longer exists.
        GanttRowDto row = ValidSpan(typeText: "Custom Activity", styleKey: "MissingStyle");

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row], GanttStyleRegistry.Empty);

        Assert.True(outcome.IsValid);
        Assert.Contains(
            outcome.Issues,
            i => i.Field == "StyleKey"
                && i.Code == GanttValidationCodes.StyleKeyUnknown
                && i.Severity == GanttValidationSeverity.Warning);
    }

    [Fact]
    public void A_resolvable_style_from_another_family_is_a_warning()
    {
        // R5.23: the key resolves, but it offers only corners, which a span cannot
        // render. Warning, not blocking: StyleKeyWritePlanner heals the cell to the
        // type default on the same pass.
        var style = new GanttStyleDefinition(
            "DelineatorStyle",
            new HashSet<GanttLabelPosition>
            {
                GanttLabelPosition.Auto,
                GanttLabelPosition.TopLeft,
                GanttLabelPosition.TopRight,
                GanttLabelPosition.None,
            },
            EntityColourCapability.Stroke);
        var registry = new GanttStyleRegistry([style]);
        GanttRowDto row = ValidSpan(
            typeText: "Custom Activity",
            styleKey: "DelineatorStyle",
            labelPositionText: "TopLeft");

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row], registry);

        Assert.True(outcome.IsValid);
        Assert.Contains(
            outcome.Issues,
            i => i.Field == "StyleKey"
                && i.Code == GanttValidationCodes.StyleKeyNotAllowedForType
                && i.Severity == GanttValidationSeverity.Warning);
    }

    [Fact]
    public void Custom_activity_uses_style_label_and_colour_capabilities()
    {
        var style = new GanttStyleDefinition(
            "MyStyle",
            new HashSet<GanttLabelPosition> { GanttLabelPosition.Inside },
            EntityColourCapability.Fill);
        var registry = new GanttStyleRegistry([style]);
        GanttRowDto badLabel = ValidSpan(
            typeText: "Custom Activity",
            styleKey: "MyStyle",
            // A position that parses but is outside the style's set. It used to be
            // "Above", which the owner ruling retired: an unparseable name can
            // only ever produce UnknownLabelPosition, so it no longer exercises
            // the capability check this test is about.
            labelPositionText: nameof(GanttLabelPosition.TopLeft));
        GanttRowDto badColour = ValidSpan(
            typeText: "Custom Activity",
            styleKey: "MyStyle",
            strokeColourText: "#FF0000");

        GanttValidationOutcome labelOutcome = GanttRowValidator.Validate([badLabel], registry);
        GanttValidationOutcome colourOutcome = GanttRowValidator.Validate([badColour], registry);

        Assert.Contains(labelOutcome.Issues, i => i.Code == GanttValidationCodes.LabelNotAllowedForType);
        Assert.Contains(colourOutcome.Issues, i => i.Code == GanttValidationCodes.ColourNotAllowedForType);
    }

    [Fact]
    public void A_delineator_ignores_a_row_style_and_refuses_a_foreign_label()
    {
        // Owner ruling 2026-12-05: the Delineator is a preset type. It ignores the
        // row's StyleKey, so the validator accepts only its catalogue corner set. A
        // position outside that set is refused even when a resolved style names it.
        IReadOnlySet<GanttLabelPosition> typeSet = EntityTypeCatalog
            .GetDefinition(GanttEntityType.Delineator)!
            .AllowedLabelPositions;
        GanttLabelPosition disallowed = Enum
            .GetValues<GanttLabelPosition>()
            .First(position => !typeSet.Contains(position));

        var style = new GanttStyleDefinition(
            "DelineatorStyle",
            new HashSet<GanttLabelPosition> { disallowed },
            EntityColourCapability.Stroke);
        var registry = new GanttStyleRegistry([style]);
        GanttRowDto row = ValidSpan(
            typeText: "Delineator",
            styleKey: "DelineatorStyle",
            labelPositionText: disallowed.ToString());

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row], registry);

        GanttValidationIssue issue = Assert.Single(
            outcome.Issues,
            i => i.Code == GanttValidationCodes.LabelNotAllowedForType);
        Assert.Equal("LabelPosition", issue.Field);
        Assert.Equal($"LabelPosition '{disallowed}' is not allowed for this Type.", issue.Message);
    }

    [Fact]
    public void A_style_key_type_without_a_registry_drops_the_colour_instead_of_refusing_it()
    {
        // Compatibility mode: with no registry the validator cannot resolve the
        // named style, so it neither checks the colour against a capability nor
        // refuses it — the event is simply left without one. Recorded explicitly
        // because "no error" and "colour kept" are different behaviours, and only
        // the first is true here.
        GanttValidationOutcome outcome = GanttRowValidator.Validate(
            [ValidSpan(typeText: "Custom Activity", styleKey: "MyStyle", fillColourText: "#12ab9F")]);

        Assert.True(outcome.IsValid);
        GanttEvent @event = Assert.Single(outcome.Events);
        Assert.Null(@event.FillColour);
        Assert.DoesNotContain(outcome.Issues, i => i.Code == GanttValidationCodes.ColourNotAllowedForType);
    }

    [Fact]
    public void A_retired_label_position_is_reported_and_never_coerced()
    {
        // ADR-0029 D6 (owner ruling 2026-09-30): a stored "Above"/"Below" is
        // REPORTED, never coerced to a neighbouring position. This is the validator
        // half of the removal, and it is the reason the enum members were deleted
        // rather than merely denied: there is nothing left to silently substitute.
        foreach (string stored in new[] { "Above", "Below" })
        {
            GanttRowDto row = ValidSpan(
                typeText: "As-Planned Activity",
                labelPositionText: stored);

            GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

            Assert.False(outcome.IsValid);
            GanttValidationIssue issue = Assert.Single(
                outcome.Issues,
                i => i.Code == GanttValidationCodes.UnknownLabelPosition);
            Assert.Equal("LabelPosition", issue.Field);
            // Reported verbatim: the message names the stored value so the analyst
            // can see which cell needs changing.
            Assert.Contains(stored, issue.Message, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void Unknown_label_position_is_a_blocking_error()
    {
        GanttRowDto row = ValidSpan(labelPositionText: "Sideways");

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.False(outcome.IsValid);
        Assert.Contains(outcome.Issues, i => i.Code == GanttValidationCodes.UnknownLabelPosition);
    }


    [Fact]
    public void Label_inside_is_not_allowed_for_milestones()
    {
        var row = new GanttRowDto(
            2,
            NewId(),
            null,
            null,
            "As-Built Milestone",
            "Pour",
            new DateOnly(2026, 9, 1),
            null,
            null,
            null,
            "Inside",
            null,
            null,
            true,
            null
        );

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.False(outcome.IsValid);
        Assert.Contains(outcome.Issues, i => i.Code == GanttValidationCodes.LabelNotAllowedForType);
    }

    [Fact]
    public void Critical_interval_with_any_label_is_a_blocking_error()
    {
        var parentId = NewId();
        GanttRowDto parent = ValidSpan(rowNumber: 2, id: parentId);
        var child = new GanttRowDto(
            3,
            NewId(),
            null,
            null,
            "Critical Interval",
            "Part",
            new DateOnly(2026, 9, 2),
            new DateOnly(2026, 9, 3),
            parentId,
            null,
            "Auto",
            null,
            null,
            true,
            null
        );

        GanttValidationOutcome outcome = GanttRowValidator.Validate([parent, child]);

        Assert.False(outcome.IsValid);
        Assert.Contains(outcome.Issues, i => i.RowNumber == 3 && i.Code == GanttValidationCodes.LabelNotAllowedForType);
    }

    [Theory]
    [InlineData("#GG0000")]
    [InlineData("red")]
    [InlineData("#FFF")]
    [InlineData("#1234567")]
    [InlineData("#1234567G")]
    public void Bad_colour_format_is_a_blocking_error(string colour)
    {
        GanttRowDto row = ValidSpan(fillColourText: colour);

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.False(outcome.IsValid);
        Assert.Contains(outcome.Issues, i => i.Field == "FillColour" && i.Code == GanttValidationCodes.BadColourFormat);
    }

    [Fact]
    public void Lowercase_colour_is_accepted_and_normalised_to_uppercase()
    {
        GanttRowDto row = ValidSpan(fillColourText: "#ff0000", strokeColourText: "#00ff00");

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.True(outcome.IsValid);
        GanttEvent @event = Assert.Single(outcome.Events);
        Assert.Equal("#FF0000", @event.FillColour);
        Assert.Equal("#00FF00", @event.StrokeColour);
    }

    [Fact]
    public void Eight_digit_colour_with_alpha_is_accepted_and_normalised_to_uppercase()
    {
        // The style and theme paths accept #RRGGBBAA, so a per-row override must
        // accept it too. The alpha byte is not dropped: OfficeStyleMapper turns it
        // into fill/line transparency and the raster renderer passes it to Skia.
        GanttRowDto row = ValidSpan(fillColourText: "#ff000080", strokeColourText: "#00ff00FF");

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.True(outcome.IsValid);
        GanttEvent @event = Assert.Single(outcome.Events);
        Assert.Equal("#FF000080", @event.FillColour);
        Assert.Equal("#00FF00FF", @event.StrokeColour);
    }

    [Fact]
    public void Fill_on_critical_interval_is_accepted()
    {
        // ADR-0027 D5 inverted this rule. It is kept as its own test rather than
        // deleted so the inversion stays visible: the identical row that was a
        // blocking error now validates, and the fill reaches the event.
        var parentId = NewId();
        GanttRowDto parent = ValidSpan(rowNumber: 2, id: parentId);
        var child = new GanttRowDto(
            3,
            NewId(),
            null,
            null,
            "Critical Interval",
            "Part",
            new DateOnly(2026, 9, 2),
            new DateOnly(2026, 9, 3),
            parentId,
            null,
            null,
            "#FF0000",
            null,
            true,
            null
        );

        GanttValidationOutcome outcome = GanttRowValidator.Validate([parent, child]);

        Assert.True(outcome.IsValid);
        GanttEvent resolved = Assert.Single(outcome.Events, e => e.Type == GanttEntityType.CriticalInterval);
        Assert.Equal("#FF0000", resolved.FillColour);
    }

    [Fact]
    public void Fill_on_procurement_is_a_capability_error()
    {
        GanttRowDto row = ValidSpan(typeText: "As-Built Procurement", fillColourText: "#FF0000");

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.False(outcome.IsValid);
        Assert.Contains(outcome.Issues, i => i.Field == "FillColour" && i.Code == GanttValidationCodes.ColourNotAllowedForType);
    }

    [Fact]
    public void Stroke_on_procurement_is_allowed()
    {
        GanttRowDto row = ValidSpan(typeText: "As-Built Procurement", strokeColourText: "#ff0000");

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.True(outcome.IsValid);
    }

    [Theory]
    [InlineData("abc")]
    [InlineData("-1")]
    [InlineData("1.5")]
    [InlineData("TRUE")]
    public void Bad_sort_order_is_a_blocking_error(string sortOrder)
    {
        GanttRowDto row = ValidSpan(sortOrder: sortOrder);

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.False(outcome.IsValid);
        Assert.Contains(outcome.Issues, i => i.Code == GanttValidationCodes.BadSortOrder);
    }

    [Fact]
    public void Blank_description_is_allowed_for_every_type()
    {
        GanttRowDto[] rows = new[]
        {
            ValidSpan(rowNumber: 2, description: null),
            new GanttRowDto(
                3,
                NewId(),
                null,
                null,
                "As-Built Milestone",
                null,
                new DateOnly(2026, 9, 1),
                null,
                null,
                null,
                null,
                null,
                null,
                true,
                null
            ),
            new GanttRowDto(
                4,
                NewId(),
                null,
                null,
                "Delineator",
                null,
                new DateOnly(2026, 9, 1),
                null,
                null,
                "DefaultDelineator",
                "None",
                null,
                null,
                true,
                null
            ),
        };

        GanttValidationOutcome outcome = GanttRowValidator.Validate(rows);

        Assert.True(outcome.IsValid);
        Assert.Equal(3, outcome.Events.Count);
    }

    [Fact]
    public void Blank_visible_resolves_to_true()
    {
        GanttRowDto row = ValidSpan() with { VisibleCell = GanttCells.Empty<bool?>() };

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.True(outcome.IsValid);
        Assert.True(Assert.Single(outcome.Events).Visible);
    }

    [Fact]
    public void Relevant_excel_error_is_one_blocking_issue_without_duplicate_required_issue()
    {
        GanttRowDto row = ValidSpan() with { StartCell = GanttCells.ExcelError<DateOnly?>(GanttExcelErrorCode.NotAvailable) };

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.False(outcome.IsValid);
        Assert.Empty(outcome.Events);
        GanttValidationIssue issue = Assert.Single(
            outcome.Issues,
            i => i.Field == "Start" && i.Code == GanttValidationCodes.CellContainsExcelError
        );
        Assert.Equal(GanttValidationSeverity.Error, issue.Severity);
        Assert.DoesNotContain(outcome.Issues, i => i.Field == "Start" && i.Code == GanttValidationCodes.StartRequired);
    }

    [Fact]
    public void Relevant_unsupported_value_is_one_blocking_issue_without_duplicate_format_issue()
    {
        GanttRowDto row = ValidSpan() with { FillColourCell = GanttCells.Unsupported<string>() };

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.False(outcome.IsValid);
        Assert.Empty(outcome.Events);
        Assert.Contains(outcome.Issues, i => i.Field == "FillColour" && i.Code == GanttValidationCodes.CellValueUnsupported);
        Assert.DoesNotContain(outcome.Issues, i => i.Field == "FillColour" && i.Code == GanttValidationCodes.BadColourFormat);
    }

    [Fact]
    public void Irrelevant_populated_cell_warns_once_and_is_not_a_format_error()
    {
        GanttRowDto row = ValidSpan(typeText: "As-Built Milestone") with
        {
            FinishCell = GanttCells.Value<DateOnly?>(new DateOnly(2026, 9, 9)),
        };

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.True(outcome.IsValid);
        Assert.Single(outcome.Events);
        GanttValidationIssue issue = Assert.Single(outcome.Issues, i => i.Field == "Finish");
        Assert.Equal(GanttValidationCodes.NotUsedByType, issue.Code);
        Assert.Equal(GanttValidationSeverity.Warning, issue.Severity);
        Assert.Null(Assert.Single(outcome.Events).Finish);
    }

    [Fact]
    public void Irrelevant_excel_error_warns_once_and_is_not_blocking()
    {
        GanttRowDto row = ValidSpan(typeText: "As-Built Milestone") with
        {
            FinishCell = GanttCells.ExcelError<DateOnly?>(GanttExcelErrorCode.Value),
        };

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.True(outcome.IsValid);
        Assert.Single(outcome.Events);
        GanttValidationIssue issue = Assert.Single(outcome.Issues, i => i.Field == "Finish");
        Assert.Equal(GanttValidationCodes.NotUsedByType, issue.Code);
        Assert.Equal(GanttValidationSeverity.Warning, issue.Severity);
        Assert.Null(Assert.Single(outcome.Events).Finish);
    }

    /// <summary>
    /// A child whose parent row does not validate as a usable event is a blocking
    /// <c>ParentInvalid</c>, and the child never reaches <c>Events</c>.
    /// </summary>
    /// <remarks>
    /// The parent is made invalid by <c>Start</c> after <c>Finish</c>, not by a blank
    /// <c>LaneId</c>. It previously carried a blank lane for that reason, so the test
    /// was passing because of the very requirement this change removes: once a blank
    /// lane became legal the parent validated and the child had no reason to be
    /// refused. The fault under test is the parent relationship, so the parent now
    /// carries a real, unrelated date fault.
    /// </remarks>
    [Fact]
    public void Critical_interval_with_invalid_parent_event_is_a_blocking_parent_invalid_issue()
    {
        var parentId = NewId();
        GanttRowDto parent = ValidSpan(
            rowNumber: 2,
            id: parentId,
            start: new DateOnly(2026, 9, 5),
            finish: new DateOnly(2026, 9, 1));
        GanttRowDto child = ValidSpan(
            rowNumber: 3,
            typeText: "Critical Interval",
            id: NewId(),
            start: new DateOnly(2026, 9, 2),
            finish: new DateOnly(2026, 9, 3),
            parentId: parentId
        );

        GanttValidationOutcome outcome = GanttRowValidator.Validate([parent, child]);

        Assert.False(outcome.IsValid);
        Assert.Contains(outcome.Issues, i => i.RowNumber == 2 && i.Code == GanttValidationCodes.StartAfterFinish);
        Assert.Contains(outcome.Issues, i => i.RowNumber == 3 && i.Code == GanttValidationCodes.ParentInvalid);
        Assert.DoesNotContain(outcome.Events, e => e.RowNumber == 3);
    }

    [Fact]
    public void Custom_activity_style_key_cell_error_is_blocking()
    {
        GanttRowDto row = ValidSpan(typeText: "Custom Activity", styleKey: "MyStyle") with
        {
            StyleKeyCell = GanttCells.ExcelError<string>(GanttExcelErrorCode.Value),
        };

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.False(outcome.IsValid);
        Assert.Contains(outcome.Issues, i => i.Field == "StyleKey" && i.Code == GanttValidationCodes.CellContainsExcelError);
    }

    /// <summary>
    /// Every independent fault on one row is reported, not just the first.
    /// </summary>
    /// <remarks>
    /// <c>LaneId</c> and <c>StackIndex</c> are SUPPLIED as malformed/negative values
    /// rather than left blank. Both cells are now optional -- blank is the normal
    /// scaffolded state and is not a fault -- so blanking them here would have
    /// quietly reduced this test's coverage of the lane/stack codes to nothing while
    /// it still passed.
    /// </remarks>
    [Fact]
    public void All_errors_returns_every_independent_fault()
    {
        var row = new GanttRowDto(
            7,
            "BAD",
            "NOT-AN-ID",
            -1,
            "As-Planned Activity",
            null,
            new DateOnly(2026, 9, 5),
            new DateOnly(2026, 9, 1),
            null,
            null,
            "Sideways",
            "red",
            null,
            true,
            "abc"
        );

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.False(outcome.IsValid);
        Assert.Empty(outcome.Events);
        Assert.Contains(outcome.Issues, i => i.Code == GanttValidationCodes.IdMissingOrMalformed);
        Assert.Contains(outcome.Issues, i => i.Code == GanttValidationCodes.LaneIdMissingOrMalformed);
        Assert.Contains(outcome.Issues, i => i.Code == GanttValidationCodes.StackIndexNegative);
        Assert.Contains(outcome.Issues, i => i.Code == GanttValidationCodes.StartAfterFinish);
        Assert.Contains(outcome.Issues, i => i.Code == GanttValidationCodes.UnknownLabelPosition);
        Assert.Contains(outcome.Issues, i => i.Code == GanttValidationCodes.BadColourFormat);
        Assert.Contains(outcome.Issues, i => i.Code == GanttValidationCodes.BadSortOrder);
        Assert.True(outcome.Issues.Count >= 5);

        // The explanation is the user-facing part: the warnings panel shows it
        // verbatim, so the interpolated values must actually be interpolated.
        Assert.Equal(
            "Id is blank or malformed; expected 'G-' plus 32 lowercase hex digits.",
            MessageFor(outcome, GanttValidationCodes.IdMissingOrMalformed));
        Assert.Equal(
            "LaneId 'NOT-AN-ID' is malformed; expected 'G-' plus 32 lowercase hex digits.",
            MessageFor(outcome, GanttValidationCodes.LaneIdMissingOrMalformed));
        Assert.Equal("StackIndex must be zero or greater.", MessageFor(outcome, GanttValidationCodes.StackIndexNegative));
        Assert.Equal("Start must not be after Finish.", MessageFor(outcome, GanttValidationCodes.StartAfterFinish));
        Assert.Equal("Unknown LabelPosition 'Sideways'.", MessageFor(outcome, GanttValidationCodes.UnknownLabelPosition));
        Assert.Equal(
            "FillColour 'red' must be '#RRGGBB' or '#RRGGBBAA'.",
            MessageFor(outcome, GanttValidationCodes.BadColourFormat));
        Assert.Equal(
            "SortOrder 'abc' must be a non-negative integer.",
            MessageFor(outcome, GanttValidationCodes.BadSortOrder));
    }

    [Fact]
    public void Every_reported_issue_carries_a_non_blank_explanation()
    {
        // R5.8 shows Message verbatim. A mutant that replaces an interpolated
        // message with "" leaves the user with an empty warning, and asserting
        // the code alone cannot notice. This pins the shape for every issue
        // this row produces, including any added later.
        var row = new GanttRowDto(
            7,
            "BAD",
            "NOT-AN-ID",
            -1,
            "As-Planned Activity",
            null,
            new DateOnly(2026, 9, 5),
            new DateOnly(2026, 9, 1),
            null,
            null,
            "Sideways",
            "red",
            null,
            true,
            "abc"
        );

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.NotEmpty(outcome.Issues);
        Assert.All(
            outcome.Issues,
            issue =>
            {
                Assert.False(
                    string.IsNullOrWhiteSpace(issue.Message),
                    $"issue code '{issue.Code}' carries a blank message");
                Assert.True(
                    issue.Message.Length > 10,
                    $"issue code '{issue.Code}' carries a message too short to explain anything: '{issue.Message}'");
            });
    }

    [Fact]
    public void Unknown_type_still_reports_other_row_faults()
    {
        var row = new GanttRowDto(7, "BAD", null, null, "Widget", null, null, null, null, null, null, null, null, true, "abc");

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.False(outcome.IsValid);
        Assert.Empty(outcome.Events);
        Assert.Contains(outcome.Issues, i => i.Code == GanttValidationCodes.IdMissingOrMalformed);
        Assert.Contains(outcome.Issues, i => i.Code == GanttValidationCodes.UnknownType);
        Assert.Contains(outcome.Issues, i => i.Code == GanttValidationCodes.BadSortOrder);

        // The unknown value is echoed back so the user can see which cell is
        // wrong, and the guidance names the catalogue size.
        Assert.Equal(
            $"Unknown Type 'Widget'; use one of the {EntityTypeCatalog.Entries.Count} catalogue display names.",
            MessageFor(outcome, GanttValidationCodes.UnknownType));
        Assert.Equal(
            "Id is blank or malformed; expected 'G-' plus 32 lowercase hex digits.",
            MessageFor(outcome, GanttValidationCodes.IdMissingOrMalformed));
    }

    [Fact]
    public void Issues_sort_by_severity_then_row_then_field_then_code()
    {
        var badRow = new GanttRowDto(5, "BAD", null, null, "Widget", null, null, null, null, null, null, null, null, true, "abc");
        var warnRow = new GanttRowDto(
            2,
            NewId(),
            null,
            null,
            "As-Built Milestone",
            null,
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

        GanttValidationOutcome outcome = GanttRowValidator.Validate([badRow, warnRow]);

        Assert.False(outcome.IsValid);
        GanttValidationIssue[] expected = outcome
            .Issues.OrderBy(i => i.Severity)
            .ThenBy(i => i.RowNumber)
            .ThenBy(i => i.Field, StringComparer.Ordinal)
            .ThenBy(i => i.Code, StringComparer.Ordinal)
            .ToArray();
        Assert.Equal(expected, outcome.Issues);
        // Errors precede the row-2 warning even though the warning has the smaller row number.
        Assert.Equal(GanttValidationSeverity.Error, outcome.Issues[0].Severity);
        Assert.Equal(GanttValidationSeverity.Warning, outcome.Issues[^1].Severity);
    }

    [Fact]
    public void Validation_is_deterministic_under_shuffled_input()
    {
        var parentId = NewId();
        GanttRowDto[] rows = new[]
        {
            ValidSpan(rowNumber: 4, id: parentId),
            ValidSpan(rowNumber: 2, id: "BAD"),
            new GanttRowDto(
                3,
                NewId(),
                null,
                null,
                "As-Built Milestone",
                null,
                new DateOnly(2026, 9, 1),
                new DateOnly(2026, 9, 9),
                null,
                null,
                null,
                null,
                null,
                true,
                null
            ),
        };

        GanttValidationOutcome first = GanttRowValidator.Validate(rows);
        GanttValidationOutcome shuffled = GanttRowValidator.Validate([rows[2], rows[0], rows[1]]);
        GanttValidationOutcome reversed = GanttRowValidator.Validate([rows[1], rows[2], rows[0]]);

        Assert.Equal(first.Issues, shuffled.Issues);
        Assert.Equal(first.Issues, reversed.Issues);
    }

    [Fact]
    public void Critical_interval_with_self_parent_is_a_blocking_cycle_error()
    {
        string id = NewId();
        GanttRowDto row = CriticalIntervalRow(2, id, id);

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.False(outcome.IsValid);
        Assert.Contains(outcome.Issues, i => i.Code == GanttValidationCodes.ParentCycle);
        Assert.Empty(outcome.Events);
    }

    [Fact]
    public void Critical_interval_with_two_node_parent_cycle_is_a_blocking_error()
    {
        string firstId = NewId();
        string secondId = NewId();
        GanttValidationOutcome outcome = GanttRowValidator.Validate([
            CriticalIntervalRow(2, firstId, secondId),
            CriticalIntervalRow(3, secondId, firstId),
        ]);

        Assert.False(outcome.IsValid);
        Assert.Equal(2, outcome.Issues.Count(i => i.Code == GanttValidationCodes.ParentCycle));
        Assert.Empty(outcome.Events);
    }

    [Fact]
    public void Critical_interval_with_longer_parent_cycle_is_a_blocking_error()
    {
        string firstId = NewId();
        string secondId = NewId();
        string thirdId = NewId();
        GanttValidationOutcome outcome = GanttRowValidator.Validate([
            CriticalIntervalRow(2, firstId, secondId),
            CriticalIntervalRow(3, secondId, thirdId),
            CriticalIntervalRow(4, thirdId, firstId),
        ]);

        Assert.False(outcome.IsValid);
        Assert.Equal(3, outcome.Issues.Count(i => i.Code == GanttValidationCodes.ParentCycle));
        Assert.Empty(outcome.Events);
    }

    [Fact]
    public void Critical_interval_child_of_an_ambiguous_interval_is_blocked_in_either_input_order()
    {
        // R5.3 D1: intervals never own, so the ambiguous interval is refused
        // for naming a duplicated id. The child's code depends on input order:
        // child-first, the parent is undecided so the ownership check fires
        // (ParentNotSpan); parent-first, the parent is already blocked so
        // propagation fires (ParentInvalid). Either way both intervals drop
        // out and the two orders agree on which rows survive.
        string ambiguousId = NewId();
        string childId = NewId();
        string duplicatedId = NewId();
        GanttRowDto child = CriticalIntervalRow(2, childId, ambiguousId);
        GanttRowDto ambiguousInterval = CriticalIntervalRow(3, ambiguousId, duplicatedId);
        GanttRowDto firstDuplicate = ValidSpan(rowNumber: 4, id: duplicatedId);
        GanttRowDto secondDuplicate = ValidSpan(rowNumber: 5, id: duplicatedId);

        GanttValidationOutcome childFirst = GanttRowValidator.Validate(
            [child, ambiguousInterval, firstDuplicate, secondDuplicate]);
        GanttValidationOutcome parentFirst = GanttRowValidator.Validate(
            [ambiguousInterval, child, firstDuplicate, secondDuplicate]);

        Assert.False(childFirst.IsValid);
        Assert.Contains(childFirst.Issues, i => i.RowNumber == 3 && i.Code == GanttValidationCodes.ParentAmbiguous);
        Assert.Contains(childFirst.Issues, i => i.RowNumber == 2 && i.Code == GanttValidationCodes.ParentNotSpan);
        Assert.DoesNotContain(childFirst.Events, e => e.RowNumber is 2 or 3);

        Assert.False(parentFirst.IsValid);
        Assert.Contains(parentFirst.Issues, i => i.RowNumber == 3 && i.Code == GanttValidationCodes.ParentAmbiguous);
        Assert.Contains(parentFirst.Issues, i => i.RowNumber == 2 && i.Code == GanttValidationCodes.ParentInvalid);
        Assert.DoesNotContain(parentFirst.Events, e => e.RowNumber is 2 or 3);

        // Both orders agree on which rows survive, even though the child's
        // finding code differs by order (see above).

        // The canonical duplicate row stays a valid event; only the two
        // Critical Intervals must drop out.
        Assert.DoesNotContain(childFirst.Events, e => e.Type == GanttEntityType.CriticalInterval);
        Assert.DoesNotContain(parentFirst.Events, e => e.Type == GanttEntityType.CriticalInterval);
    }

    [Fact]
    public void Critical_interval_child_of_a_cycle_is_blocked_as_parent_invalid()
    {
        string firstId = NewId();
        string secondId = NewId();
        string childId = NewId();
        GanttRowDto child = CriticalIntervalRow(4, childId, firstId);

        GanttValidationOutcome outcome = GanttRowValidator.Validate([
            CriticalIntervalRow(2, firstId, secondId),
            CriticalIntervalRow(3, secondId, firstId),
            child,
        ]);

        Assert.False(outcome.IsValid);
        Assert.Contains(outcome.Issues, i => i.RowNumber == 4 && i.Code == GanttValidationCodes.ParentInvalid);
        Assert.DoesNotContain(outcome.Events, e => e.Id.Value == childId);
    }

    [Fact]
    public void Fill_on_a_critical_interval_is_accepted_and_reaches_the_event()
    {
        // ADR-0027 D5/D6. The entity renders as a filled rectangle, so a user
        // FillColour override is now permitted. This is the POSITIVE test for the
        // changed path: before the capability flip this row was a blocking error,
        // and a preset that fills while the validator refuses the user's own fill
        // is a defect that looks like a rendering choice.
        string parentId = NewId();
        string childId = NewId();
        GanttRowDto parent = ValidSpan(typeText: "As-Planned Activity") with { IdCell = GanttCells.Value(parentId) };
        GanttRowDto child = CriticalIntervalRow(2, childId, parentId, "#0000FF");

        GanttValidationOutcome outcome = GanttRowValidator.Validate([parent, child]);

        Assert.True(outcome.IsValid, "A fill override on a critical interval is now legal.");

        // And it must actually REACH the event, not merely stop being an error: a
        // silent drop here would be the same class of defect as a silent refusal.
        GanttEvent resolved = Assert.Single(outcome.Events, e => e.Id.Value == childId);
        Assert.Equal("#0000FF", resolved.FillColour);
    }

    [Fact]
    public void Stroke_on_a_critical_interval_stays_allowed()
    {
        // The capability gained Fill; Stroke must not have been lost in the flip.
        string parentId = NewId();
        GanttRowDto parent = ValidSpan(typeText: "As-Planned Activity") with { IdCell = GanttCells.Value(parentId) };
        GanttRowDto child = CriticalIntervalRow(2, NewId(), parentId) with
        {
            StrokeColourCell = GanttCells.Value("#FF00FF"),
        };

        GanttValidationOutcome outcome = GanttRowValidator.Validate([parent, child]);

        Assert.True(outcome.IsValid);
    }

    [Fact]
    public void Critical_interval_cycle_member_with_a_field_error_is_not_reported_as_a_cycle()
    {
        string firstId = NewId();
        string secondId = NewId();
        GanttValidationOutcome outcome = GanttRowValidator.Validate([
            // The field error this test needs used to be a FillColour override on a
            // critical interval, which ADR-0027 D5 made LEGAL. LabelPosition is
            // used instead: a critical interval still permits only `None`, so
            // "Left" is a real field error that must suppress the cycle report
            // without being misreported as one.
            CriticalIntervalRow(2, firstId, secondId) with
            {
                LabelPositionCell = GanttCells.Value("Left"),
            },
            CriticalIntervalRow(3, secondId, firstId),
        ]);

        Assert.False(outcome.IsValid);
        Assert.Contains(
            outcome.Issues,
            i => i.RowNumber == 2 && i.Code == GanttValidationCodes.LabelNotAllowedForType);
        Assert.DoesNotContain(
            outcome.Issues,
            i => i.RowNumber == 2 && i.Code == GanttValidationCodes.ParentCycle);
        Assert.Contains(outcome.Issues, i => i.RowNumber == 3 && i.Code == GanttValidationCodes.ParentInvalid);
    }

    [Fact]
    public void Critical_interval_cycle_reports_are_identical_under_shuffled_input()
    {
        string firstId = NewId();
        string secondId = NewId();
        string thirdId = NewId();
        GanttRowDto[] rows =
        [
            CriticalIntervalRow(2, firstId, secondId),
            CriticalIntervalRow(3, secondId, thirdId),
            CriticalIntervalRow(4, thirdId, firstId),
        ];

        GanttValidationOutcome ordered = GanttRowValidator.Validate(rows);
        GanttValidationOutcome shuffled = GanttRowValidator.Validate([rows[2], rows[0], rows[1]]);

        Assert.Equal(ordered.Issues, shuffled.Issues);
    }

    /// <summary>
    /// A self-reference on a child ACTIVITY is a cycle, not a depth problem.
    /// </summary>
    /// <remarks>
    /// <b>The regression this pins.</b> The cycle walk keyed on
    /// <c>Type == CriticalInterval</c>, so a span row naming itself was never walked.
    /// It reached the depth rule instead, whose "parent" was the row itself and whose
    /// <c>ParentId</c> was non-null, and the user was told the row "is itself a
    /// child" — a complaint about nesting depth on a row that is not nested at all.
    /// </remarks>
    [Fact]
    public void A_self_referencing_activity_is_a_parent_cycle_not_a_depth_finding()
    {
        string id = NewId();
        GanttRowDto row = ValidSpan(rowNumber: 2, id: id, parentId: id);

        GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

        Assert.False(outcome.IsValid);
        Assert.Contains(outcome.Issues, i => i.Code == GanttValidationCodes.ParentCycle);
        Assert.DoesNotContain(outcome.Issues, i => i.Code == GanttValidationCodes.HierarchyTooDeep);
        Assert.Empty(outcome.Events);
    }

    /// <summary>
    /// A two-activity cycle reports ParentCycle on both rows, under either order.
    /// </summary>
    /// <remarks>
    /// The counterpart to the self-reference case, and the one that proves the walk
    /// follows a real cycle rather than only noticing a row pointing at itself. The
    /// reversed table is the load-bearing half: an authoring surface may place a child
    /// above its parent, so the findings must not depend on the order.
    /// </remarks>
    [Fact]
    public void A_two_activity_cycle_is_reported_in_either_input_order()
    {
        string firstId = NewId();
        string secondId = NewId();
        List<GanttRowDto> forward =
        [
            ValidSpan(rowNumber: 2, id: firstId, parentId: secondId),
            ValidSpan(rowNumber: 3, id: secondId, parentId: firstId),
        ];
        List<GanttRowDto> reversed = [.. Enumerable.Reverse(forward)];

        GanttValidationOutcome ordered = GanttRowValidator.Validate(forward);
        GanttValidationOutcome shuffled = GanttRowValidator.Validate(reversed);

        foreach (GanttValidationOutcome outcome in new[] { ordered, shuffled })
        {
            Assert.False(outcome.IsValid);
            Assert.Equal(2, outcome.Issues.Count(i => i.Code == GanttValidationCodes.ParentCycle));
            Assert.DoesNotContain(outcome.Issues, i => i.Code == GanttValidationCodes.HierarchyTooDeep);
            Assert.Empty(outcome.Events);
        }

        Assert.Equal(
            ordered.Issues.Select(i => (i.RowNumber, i.Code)).OrderBy(x => x.RowNumber),
            shuffled.Issues.Select(i => (i.RowNumber, i.Code)).OrderBy(x => x.RowNumber));
    }

    /// <summary>
    /// A four-level chain reports the same findings in either input order.
    /// </summary>
    /// <remarks>
    /// The depth rule is order-sensitive by construction: a row whose parent is
    /// already blocked is refused by <c>PropagateBlockedParents</c> rather than by the
    /// depth rule, so the pass order decides which of two accurate descriptions a row
    /// receives. This pins that the reversed table produces the same set, which is the
    /// determinism the rest of the hierarchy contract claims.
    /// </remarks>
    [Fact]
    public void A_four_level_chain_reports_identically_in_either_input_order()
    {
        string topId = NewId();
        string levelTwoId = NewId();
        string levelThreeId = NewId();
        List<GanttRowDto> forward =
        [
            ValidSpan(rowNumber: 2, id: topId),
            ValidSpan(rowNumber: 3, id: levelTwoId, parentId: topId),
            ValidSpan(rowNumber: 4, id: levelThreeId, parentId: levelTwoId),
            ValidSpan(rowNumber: 5, parentId: levelThreeId),
        ];
        List<GanttRowDto> reversed = [.. Enumerable.Reverse(forward)];

        GanttValidationOutcome ordered = GanttRowValidator.Validate(forward);
        GanttValidationOutcome shuffled = GanttRowValidator.Validate(reversed);

        Assert.False(ordered.IsValid);
        Assert.Equal(
            ordered.Issues.Select(i => (i.RowNumber, i.Field, i.Code, i.Severity))
                .OrderBy(x => x.RowNumber).ThenBy(x => x.Code, StringComparer.Ordinal),
            shuffled.Issues.Select(i => (i.RowNumber, i.Field, i.Code, i.Severity))
                .OrderBy(x => x.RowNumber).ThenBy(x => x.Code, StringComparer.Ordinal));

        // The chain really does exceed the supported depth, so this is not a pair of
        // vacuously-empty outcomes being compared.
        Assert.Contains(ordered.Issues, i => i.Code == GanttValidationCodes.HierarchyTooDeep);
    }

    private static GanttRowDto CriticalIntervalRow(int rowNumber, string id, string parentId, string? fillColourText = null) =>
        new(
            rowNumber,
            id,
            NewLaneId(),
            0,
            "Critical Interval",
            "Critical part",
            new DateOnly(2026, 9, 1),
            new DateOnly(2026, 9, 1),
            parentId,
            null,
            null,
            fillColourText,
            null,
            true,
            null
        );

    [Fact]
    public void Validation_preserves_exact_type_case_and_accepts_valid_label_under_tr_tr()
    {
        CultureInfo originalCulture = CultureInfo.CurrentCulture;
        try
        {
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("tr-TR");

            // The #RRGGBB/#RRGGBBAA contract has no i/I, so this pins exact label
            // and type behaviour plus colour normalization; it does not claim to
            // distinguish Turkish casing for hex colours.
            GanttRowDto row = ValidSpan(fillColourText: "#ff0000", sortOrder: "3", labelPositionText: "Inside");
            GanttValidationOutcome outcome = GanttRowValidator.Validate([row]);

            Assert.True(outcome.IsValid);
            GanttEvent @event = Assert.Single(outcome.Events);
            Assert.Equal("#FF0000", @event.FillColour);
            Assert.Equal(GanttLabelPosition.Inside, @event.LabelPosition);
            Assert.False(GanttRowValidator.Validate([ValidSpan(typeText: "as-planned activity")]).IsValid);
        }
        finally
        {
            CultureInfo.CurrentCulture = originalCulture;
        }
    }
}
