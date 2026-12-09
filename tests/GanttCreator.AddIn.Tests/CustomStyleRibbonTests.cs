using System.Globalization;
using ExcelDna.Integration.CustomUI;
using GanttCreator.Core;
using GanttCreator.Office;
using Moq;

namespace GanttCreator.AddIn.Tests;

/// <summary>
/// Contract tests for the R5.6a custom-style controls: the item list is the
/// configuration registry's user-created (non-built-in) keys in catalogue
/// order, the dropdown enables only for exactly one style-key-type body row
/// with at least one custom style existing, a built-in assignment reads as
/// no match, and the command re-checks the selection at execution (ruling 1).
/// </summary>
/// <remarks>
/// The class shares the <c>diagnostics-service</c> collection because
/// <see cref="RibbonStateService"/> is a session singleton armed by
/// <see cref="AddInHost.AutoOpen"/>; xUnit runs a collection's classes
/// sequentially, so the host lifecycle tests cannot race these.
/// </remarks>
[Collection("diagnostics-service")]
public sealed class CustomStyleRibbonTests : IDisposable
{
    public CustomStyleRibbonTests() => RibbonStateService.Reset();

    public void Dispose()
    {
        RibbonStateService.Reset();
        GC.SuppressFinalize(this);
    }
    /// <summary>
    /// Builds one table body row through the normalised DTO shape; the style
    /// key sits in its normalised position so a test can pin a blank cell, a
    /// built-in assignment, or a custom assignment without touching Excel.
    /// </summary>
    private static GanttRowDto Row(string type, string? styleKey) => new(
        1,
        "G-" + new string('0', 31) + 'a',
        null,
        null,
        type,
        null,
        null,
        null,
        null,
        styleKey,
        null,
        null,
        null,
        null,
        null);

    /// <summary>
    /// The first code-owned built-in preset key, used to seed a registry
    /// entry that must NEVER appear in the dropdown.
    /// </summary>
    private static string BuiltInKey => GanttCatalogues.StylePresets[0].StyleKey;

    /// <summary>
    /// Arms the service with a single-selected body row of the given type and
    /// a registry carrying the given style keys (built-in key first, then the
    /// customs), and activates it.
    /// </summary>
    private static RibbonStateService ArmWithRow(
        TestSelectionIdentifier selection,
        GanttRowDto row,
        params string[] customKeys) =>
        ArmWithRow(RibbonStateService.Instance, selection, row, customKeys);

    private static RibbonStateService ArmWithRow(
        RibbonStateService service,
        TestSelectionIdentifier selection,
        GanttRowDto row,
        params string[] customKeys)
    {
        var definitions = new List<GanttStyleDefinition>
        {
            new(
                BuiltInKey,
                new HashSet<GanttLabelPosition>([GanttLabelPosition.Auto]),
                EntityColourCapability.Fill),
        };
        foreach (string key in customKeys)
        {
            definitions.Add(new GanttStyleDefinition(
                key,
                new HashSet<GanttLabelPosition>([GanttLabelPosition.Auto]),
                EntityColourCapability.StyleDefined));
        }

        service.SetApplicationAdapter(new TestExcelApplicationAdapter());
        service.SetSelectionIdentifier(selection);
        service.SetRibbon(null);

        var reader = new Mock<IGanttTableReader>();
        reader.Setup(item => item.Read(It.IsAny<GanttChartRef?>())).Returns(GanttTableReadOutcome.Ok([row]));
        service.SetTableReader(reader.Object);

        var catalogues = new Mock<IConfigCatalogueReader>();
        catalogues.Setup(item => item.Read()).Returns(
            ConfigReadOutcome.Ok(
                "W-1",
                new Dictionary<string, string>(),
                new GanttStyleRegistry(definitions),
                new Dictionary<string, double>()));
        service.SetCatalogueReader(catalogues.Object);

        service.Activate();
        return service;
    }

    private static SelectionFacts SingleRow() => new(true, true, 1, false, 1);

    // R5.27 increment 3 (owner ruling 2026-12-08): the custom-style control is a bank of
    // menu rows (sty1..sty20), not the retired ddnCustomStyle drop-down. R5.28 increment 5
    // (rulings D2/D3) keeps row 1 visible on the chart arm and makes enablement carry the
    // empty state, so these facts assert visibility and enablement separately.
    [Fact]
    public void The_style_menu_is_unavailable_when_the_selection_is_not_one_body_row_keeps_the_list_visible_and_disabled()
    {
        var selection = new TestSelectionIdentifier
        {
            Facts = new SelectionFacts(true, false, null, true, 0),
        };
        var service = ArmWithRow(
            selection,
            Row(EntityTypeCatalog.Format(GanttEntityType.CustomActivity), null),
            "MyStyle");

        Assert.False(service.IsCustomStyleMenuAvailable());
        Assert.True(GanttRibbon.GetCustomStyleRowVisible(StyleRow(1), service));
        Assert.False(GanttRibbon.GetCustomStyleRowEnabled(StyleRow(1), service));
    }

    [Fact]
    public void The_style_menu_is_available_for_a_single_custom_activity_row_with_custom_styles()
    {
        var selection = new TestSelectionIdentifier { Facts = SingleRow() };
        var service = ArmWithRow(
            selection,
            Row(EntityTypeCatalog.Format(GanttEntityType.CustomActivity), null),
            "MyStyle");

        Assert.True(service.IsCustomStyleMenuAvailable());
        Assert.True(GanttRibbon.GetCustomStyleRowVisible(StyleRow(1), service));
        Assert.True(GanttRibbon.GetCustomStyleRowEnabled(StyleRow(1), service));
    }

    [Fact]
    public void The_style_menu_is_available_for_a_single_custom_milestone_row()
    {
        // R5.6a: Custom Milestone is a style-key type exactly as Custom
        // Activity is, so the assignment rows enable for it too.
        var selection = new TestSelectionIdentifier { Facts = SingleRow() };
        var service = ArmWithRow(
            selection,
            Row(EntityTypeCatalog.Format(GanttEntityType.CustomMilestone), null),
            "MyStyle");

        Assert.True(service.IsCustomStyleMenuAvailable());
        Assert.True(GanttRibbon.GetCustomStyleRowVisible(StyleRow(1), service));
        Assert.True(GanttRibbon.GetCustomStyleRowEnabled(StyleRow(1), service));
    }

    [Fact]
    public void The_style_menu_is_unavailable_when_no_custom_style_exists()
    {
        // Positive test for the empty-options gate: only built-ins are registered. Row 1
        // still shows the None clear item (D2), but disabled, and row 2 is hidden because
        // the rule reads CustomStyleOptions rather than the None-inclusive count.
        var selection = new TestSelectionIdentifier { Facts = SingleRow() };
        var service = ArmWithRow(
            selection,
            Row(EntityTypeCatalog.Format(GanttEntityType.CustomActivity), null));

        Assert.Equal(1, service.GetCustomStyleCount()); // the leading <c>None</c> clear item
        Assert.False(service.IsCustomStyleMenuAvailable());
        Assert.True(GanttRibbon.GetCustomStyleRowVisible(StyleRow(1), service));
        Assert.Equal("None", GanttRibbon.GetCustomStyleRowLabel(StyleRow(1), service));
        Assert.False(GanttRibbon.GetCustomStyleRowEnabled(StyleRow(1), service));
        Assert.False(GanttRibbon.GetCustomStyleRowVisible(StyleRow(2), service));
    }

    [Fact]
    public void The_style_menu_is_unavailable_for_a_non_style_type_even_with_custom_styles()
    {
        var selection = new TestSelectionIdentifier { Facts = SingleRow() };
        var service = ArmWithRow(
            selection,
            Row(EntityTypeCatalog.Format(GanttEntityType.AsPlannedActivity), null),
            "MyStyle");

        // The rows are visible because the registry has one entry, but disabled because
        // the selection is not on a style-key row (Custom Activity / Custom Milestone).
        // The item list always reflects the current catalogue: None + MyStyle = 2 items.
        Assert.False(service.IsCustomStyleMenuAvailable());
        Assert.True(GanttRibbon.GetCustomStyleRowVisible(StyleRow(1), service));
        Assert.True(GanttRibbon.GetCustomStyleRowVisible(StyleRow(2), service));
        Assert.False(GanttRibbon.GetCustomStyleRowEnabled(StyleRow(1), service));
        Assert.False(GanttRibbon.GetCustomStyleRowEnabled(StyleRow(2), service));
        Assert.Equal(2, service.GetCustomStyleCount()); // None + MyStyle
    }

    /// <summary>
    /// R5.28 increment 5 (ruling D2): zero user-created styles still show row 1, always
    /// reading <c>None</c> because the existing projection owns that word, and it is
    /// disabled. Row 2 is hidden: the visibility rule reads <c>CustomStyleOptions</c>, not
    /// the count that includes <c>None</c>.
    /// </summary>
    [Fact]
    public void Zero_user_styles_shows_one_disabled_none_row()
    {
        var selection = new TestSelectionIdentifier { Facts = SingleRow() };
        var service = ArmWithRow(
            selection,
            Row(EntityTypeCatalog.Format(GanttEntityType.CustomActivity), null));

        Assert.True(GanttRibbon.GetCustomStyleRowVisible(StyleRow(1), service));
        Assert.Equal("None", GanttRibbon.GetCustomStyleRowLabel(StyleRow(1), service));
        Assert.False(GanttRibbon.GetCustomStyleRowEnabled(StyleRow(1), service));
        Assert.False(GanttRibbon.GetCustomStyleRowVisible(StyleRow(2), service));
    }

    /// <summary>
    /// R5.28 increment 5: one user style lists the <c>None</c> row and the style row, and
    /// both stay disabled while no single style-key row is selected.
    /// </summary>
    [Fact]
    public void One_user_style_lists_none_and_the_style_and_disables_them_without_an_eligible_row()
    {
        var selection = new TestSelectionIdentifier
        {
            Facts = new SelectionFacts(true, false, null, true, 0),
        };
        var service = ArmWithRow(
            selection,
            Row(EntityTypeCatalog.Format(GanttEntityType.CustomActivity), null),
            "Alpha");

        Assert.Equal("None", GanttRibbon.GetCustomStyleRowLabel(StyleRow(1), service));
        Assert.Equal("Alpha", GanttRibbon.GetCustomStyleRowLabel(StyleRow(2), service));
        Assert.False(GanttRibbon.GetCustomStyleRowVisible(StyleRow(3), service));
        Assert.False(GanttRibbon.GetCustomStyleRowEnabled(StyleRow(1), service));
        Assert.False(GanttRibbon.GetCustomStyleRowEnabled(StyleRow(2), service));
    }

    /// <summary>
    /// Final review finding 1: both row predicates bound against the user-created
    /// style collection, so one user style shows exactly rows 1 and 2, and the
    /// <c>None</c>-inclusive projection is exactly one more. A projection that
    /// gained an item would expose row 3 for one user style, so the relationship
    /// is pinned here instead of resting on the coincidence of the two counts.
    /// </summary>
    [Fact]
    public void The_row_bound_reads_the_user_style_count_and_the_none_inclusive_projection_is_exactly_one_more()
    {
        var selection = new TestSelectionIdentifier { Facts = SingleRow() };
        var service = ArmWithRow(
            selection,
            Row(EntityTypeCatalog.Format(GanttEntityType.CustomActivity), null),
            "Alpha");

        Assert.Equal(1, service.GetUserCustomStyleCount());
        Assert.Equal(service.GetUserCustomStyleCount() + 1, service.GetCustomStyleCount());

        Assert.True(GanttRibbon.GetCustomStyleRowVisible(StyleRow(1), service));
        Assert.True(GanttRibbon.GetCustomStyleRowVisible(StyleRow(2), service));
        Assert.False(GanttRibbon.GetCustomStyleRowVisible(StyleRow(3), service));

        Assert.True(GanttRibbon.GetCustomStyleRowEnabled(StyleRow(1), service));
        Assert.True(GanttRibbon.GetCustomStyleRowEnabled(StyleRow(2), service));
        Assert.False(GanttRibbon.GetCustomStyleRowEnabled(StyleRow(3), service));
    }

    /// <summary>
    /// R5.28 increment 5: an eligible custom row enables the visible rows and leaves the
    /// hidden row past the registry disabled.
    /// </summary>
    [Fact]
    public void An_eligible_custom_row_enables_the_visible_style_rows()
    {
        var selection = new TestSelectionIdentifier { Facts = SingleRow() };
        var service = ArmWithRow(
            selection,
            Row(EntityTypeCatalog.Format(GanttEntityType.CustomActivity), null),
            "Alpha");

        Assert.True(GanttRibbon.GetCustomStyleRowEnabled(StyleRow(1), service));
        Assert.True(GanttRibbon.GetCustomStyleRowEnabled(StyleRow(2), service));
        Assert.False(GanttRibbon.GetCustomStyleRowEnabled(StyleRow(3), service));
    }

    /// <summary>
    /// R5.28 increment 5 positive test: the enablement callback includes the index bound,
    /// so a stale row past the registry is refused even while the menu is available.
    /// </summary>
    [Fact]
    public void The_row_enablement_callback_refuses_a_row_beyond_the_registry()
    {
        var selection = new TestSelectionIdentifier { Facts = SingleRow() };
        var service = ArmWithRow(
            selection,
            Row(EntityTypeCatalog.Format(GanttEntityType.CustomActivity), null),
            "Alpha");

        Assert.True(service.IsCustomStyleMenuAvailable());
        Assert.False(GanttRibbon.GetCustomStyleRowEnabled(StyleRow(5), service));
        Assert.False(GanttRibbon.GetCustomStyleRowEnabled(StyleRow(RibbonControlIds.CustomStyleRowCount + 1), service));
    }

    [Fact]
    public void The_dropdown_offers_only_user_created_keys_in_catalogue_order()
    {
        var selection = new TestSelectionIdentifier { Facts = SingleRow() };
        var service = ArmWithRow(
            selection,
            Row(EntityTypeCatalog.Format(GanttEntityType.CustomActivity), null),
            "Alpha", "Beta");

        Assert.Equal(3, service.GetCustomStyleCount()); // <c>None</c> plus the two custom styles
        Assert.Equal("None", service.GetCustomStyleItemID(0));
        Assert.Equal("Alpha", service.GetCustomStyleItemID(1));
        Assert.Equal("Beta", service.GetCustomStyleItemID(2));
        Assert.Equal("None", service.GetCustomStyleItemLabel(0));
        Assert.Equal("Alpha", service.GetCustomStyleItemLabel(1));
        Assert.Equal("Beta", service.GetCustomStyleItemLabel(2));

        // The built-in key seeded into the registry is never offered.
        for (var index = 0; index < service.GetCustomStyleCount(); index++)
        {
            Assert.NotEqual(BuiltInKey, service.GetCustomStyleItemID(index));
        }
    }

    [Fact]
    public void The_leading_item_is_the_none_clear_item_and_count_includes_it()
    {
        var selection = new TestSelectionIdentifier { Facts = SingleRow() };

        // Count always includes the leading <c>None</c> clear item.
        var withStyles = ArmWithRow(
            selection,
            Row(EntityTypeCatalog.Format(GanttEntityType.CustomActivity), null),
            "Alpha", "Beta");
        Assert.Equal(3, withStyles.GetCustomStyleCount());
        Assert.Equal("None", withStyles.GetCustomStyleItemID(0));
        Assert.Equal("None", withStyles.GetCustomStyleItemLabel(0));
        Assert.Equal("Alpha", withStyles.GetCustomStyleItemID(1));
        Assert.Equal("Beta", withStyles.GetCustomStyleItemID(2));

        // No custom styles: only <c>None</c> is offered, so the dropdown never
        // presents an empty list that Excel would misread as index 0.
        var noneOnly = ArmWithRow(
            selection,
            Row(EntityTypeCatalog.Format(GanttEntityType.CustomActivity), null));
        Assert.Equal(1, noneOnly.GetCustomStyleCount());
        Assert.Equal("None", noneOnly.GetCustomStyleItemID(0));
        Assert.Equal("None", noneOnly.GetCustomStyleItemLabel(0));

        // A blank style key selects <c>None</c> (index 0).
        var blank = ArmWithRow(
            selection,
            Row(EntityTypeCatalog.Format(GanttEntityType.CustomActivity), null),
            "Alpha");
        Assert.Equal(0, blank.GetCustomStyleSelectedIndex());
    }

    [Fact]
    public void Out_of_range_indices_yield_empty_items()
    {
        var selection = new TestSelectionIdentifier { Facts = SingleRow() };
        var service = ArmWithRow(
            selection,
            Row(EntityTypeCatalog.Format(GanttEntityType.CustomActivity), null),
            "MyStyle");

        Assert.Equal(string.Empty, service.GetCustomStyleItemID(-1));
        Assert.Equal(string.Empty, service.GetCustomStyleItemID(2)); // out of range: <c>None</c> + one custom style
        Assert.Equal(string.Empty, service.GetCustomStyleItemLabel(5));
    }

    [Fact]
    public void The_selected_index_matches_the_row_custom_key()
    {
        var selection = new TestSelectionIdentifier { Facts = SingleRow() };
        var service = ArmWithRow(
            selection,
            Row(EntityTypeCatalog.Format(GanttEntityType.CustomActivity), "Beta"),
            "Alpha", "Beta");

        Assert.Equal(2, service.GetCustomStyleSelectedIndex()); // "Beta" is options[1], so it projects to index 2 (<c>None</c> leads)
    }

    [Fact]
    public void The_selected_index_is_zero_for_a_blank_or_builtin_style_key()
    {
        var selection = new TestSelectionIdentifier { Facts = SingleRow() };
        var blank = ArmWithRow(
            selection,
            Row(EntityTypeCatalog.Format(GanttEntityType.CustomActivity), null),
            "MyStyle");
        Assert.Equal(0, blank.GetCustomStyleSelectedIndex());

        RibbonStateService.Reset();

        var builtIn = ArmWithRow(
            selection,
            Row(EntityTypeCatalog.Format(GanttEntityType.CustomActivity), BuiltInKey),
            "MyStyle");
        Assert.Equal(0, builtIn.GetCustomStyleSelectedIndex());
    }

    [Fact]
    public void A_style_created_after_the_capture_appears_once_the_ribbon_state_is_refreshed()
    {
        // R5.6a: the dropdown's items are projected from the workbook's style
        // registry at capture time. A style the user creates in the Theme
        // settings dialog is only reachable once the ribbon state has been
        // re-captured, which is what the post-command hook does.
        var selection = new TestSelectionIdentifier { Facts = SingleRow() };
        var service = ArmWithRow(
            selection,
            Row(EntityTypeCatalog.Format(GanttEntityType.CustomActivity), null));

        Assert.Equal(1, service.GetCustomStyleCount()); // only the leading <c>None</c> item

        // The user creates a style in the Theme settings dialog: the workbook
        // now carries it, so the next read projects it.
        var created = new List<GanttStyleDefinition>
        {
            new(
                BuiltInKey,
                new HashSet<GanttLabelPosition>([GanttLabelPosition.Auto]),
                EntityColourCapability.Fill),
            new(
                "Created",
                new HashSet<GanttLabelPosition>([GanttLabelPosition.Auto]),
                EntityColourCapability.StyleDefined),
        };
        var catalogues = new Mock<IConfigCatalogueReader>();
        catalogues.Setup(item => item.Read()).Returns(
            ConfigReadOutcome.Ok(
                "W-1",
                new Dictionary<string, string>(),
                new GanttStyleRegistry(created),
                new Dictionary<string, double>()));
        service.SetCatalogueReader(catalogues.Object);

        service.Refresh();

        Assert.Equal(2, service.GetCustomStyleCount());
        Assert.Equal("Created", service.GetCustomStyleItemID(1));
    }

    [Fact]
    public void The_ribbon_callbacks_route_through_the_state_service()
    {
        // Excel dispatches these by reflection, so a rename in either layer is
        // a live defect; the routing overloads pin the wiring without the
        // session singleton.
        var selection = new TestSelectionIdentifier { Facts = SingleRow() };
        var service = ArmWithRow(
            selection,
            Row(EntityTypeCatalog.Format(GanttEntityType.CustomActivity), null),
            "MyStyle");
        var control = new Mock<IRibbonControl>().Object;

        Assert.Equal(service.GetCustomStyleCount(), GanttRibbon.GetCustomStyleCount(control, service));
        Assert.Equal(service.GetCustomStyleItemID(0), GanttRibbon.GetCustomStyleItemID(control, 0, service));
        Assert.Equal(service.GetCustomStyleItemLabel(0), GanttRibbon.GetCustomStyleItemLabel(control, 0, service));
        Assert.Equal(
            service.GetCustomStyleSelectedIndex(),
            GanttRibbon.GetCustomStyleSelectedIndex(control, service));
    }

    [Fact]
    public void A_null_state_service_is_refused_by_every_custom_style_callback()
    {
        var control = new Mock<IRibbonControl>().Object;

        Assert.Throws<ArgumentNullException>(() => GanttRibbon.GetCustomStyleCount(control, null!));
        Assert.Throws<ArgumentNullException>(() => GanttRibbon.GetCustomStyleItemID(control, 0, null!));
        Assert.Throws<ArgumentNullException>(() => GanttRibbon.GetCustomStyleItemLabel(control, 0, null!));
        Assert.Throws<ArgumentNullException>(() => GanttRibbon.GetCustomStyleSelectedIndex(control, null!));
        Assert.Throws<ArgumentNullException>(() => GanttRibbon.OnCustomStyleChange(control, "MyStyle", null!));
        // R5.27 increment 3: the three row callbacks carry the same guard. R5.28
        // increment 5 adds the enablement getter to the same contract, and R5.29
        // increment A adds the pressed getter and the toggle's bool argument.
        Assert.Throws<ArgumentNullException>(() => GanttRibbon.GetCustomStyleRowLabel(control, null!));
        Assert.Throws<ArgumentNullException>(() => GanttRibbon.GetCustomStyleRowVisible(control, null!));
        Assert.Throws<ArgumentNullException>(() => GanttRibbon.GetCustomStyleRowEnabled(control, null!));
        Assert.Throws<ArgumentNullException>(() => GanttRibbon.GetCustomStyleRowPressed(control, null!));
        Assert.Throws<ArgumentNullException>(() => GanttRibbon.OnCustomStyleRowPick(control, false, null!));
    }

    [Fact]
    public void An_unarmed_service_reports_an_empty_style_list_rather_than_throwing()
    {
        var control = new Mock<IRibbonControl>().Object;
        var service = new RibbonStateService();

        Assert.Equal(1, GanttRibbon.GetCustomStyleCount(control, service)); // the leading <c>None</c> item
        Assert.Equal(0, GanttRibbon.GetCustomStyleSelectedIndex(control, service));
        Assert.Equal("None", GanttRibbon.GetCustomStyleItemLabel(control, 0, service));
        Assert.Equal("None", GanttRibbon.GetCustomStyleItemID(control, 0, service));
        Assert.Equal("None", GanttRibbon.GetCustomStyleRowLabel(StyleRow(1), service));
        // No workbook means the chart arm is not live, so even row 1 is hidden.
        Assert.False(GanttRibbon.GetCustomStyleRowVisible(StyleRow(1), service));
        Assert.False(GanttRibbon.GetCustomStyleRowEnabled(StyleRow(1), service));
    }

    /// <summary>
    /// R5.27 increment 3: row 1 projects the <c>None</c> clear item, the next rows follow
    /// the registry, and a row whose index reaches the count projects an empty label. The
    /// old dropdown's item-id/item-label pair is the same projection, now addressed by row.
    /// </summary>
    [Fact]
    public void The_style_row_label_projects_none_then_the_registry_and_empty_past_the_count()
    {
        var selection = new TestSelectionIdentifier { Facts = SingleRow() };
        var service = ArmWithRow(
            selection,
            Row(EntityTypeCatalog.Format(GanttEntityType.CustomActivity), null),
            "Alpha", "Beta");

        Assert.Equal(RibbonDropdownProjection.NoneLabel, GanttRibbon.GetCustomStyleRowLabel(StyleRow(1), service));
        Assert.Equal("Alpha", GanttRibbon.GetCustomStyleRowLabel(StyleRow(2), service));
        Assert.Equal("Beta", GanttRibbon.GetCustomStyleRowLabel(StyleRow(3), service));
        Assert.Equal(string.Empty, GanttRibbon.GetCustomStyleRowLabel(StyleRow(4), service));
        Assert.Equal(
            string.Empty,
            GanttRibbon.GetCustomStyleRowLabel(StyleRow(RibbonControlIds.CustomStyleRowCount), service));
    }

    /// <summary>
    /// R5.28 increment 5 (ruling D2): visibility follows the registry and the chart arm,
    /// not the selection. Row 1 is the always-visible <c>None</c> row; rows 2-20 appear
    /// while the user-created list has an entry at their index; a row past the count is
    /// hidden. Enablement is the part that follows the selection.
    /// </summary>
    [Fact]
    public void The_style_rows_are_visible_inside_the_registry_and_hidden_past_it()
    {
        var noSelection = new TestSelectionIdentifier
        {
            Facts = new SelectionFacts(true, false, null, true, 0),
        };
        var unavailable = ArmWithRow(
            noSelection,
            Row(EntityTypeCatalog.Format(GanttEntityType.CustomActivity), null),
            "MyStyle");
        Assert.True(GanttRibbon.GetCustomStyleRowVisible(StyleRow(1), unavailable));
        Assert.True(GanttRibbon.GetCustomStyleRowVisible(StyleRow(2), unavailable));
        Assert.False(GanttRibbon.GetCustomStyleRowVisible(StyleRow(3), unavailable));
        Assert.False(GanttRibbon.GetCustomStyleRowEnabled(StyleRow(1), unavailable));

        RibbonStateService.Reset();

        var selection = new TestSelectionIdentifier { Facts = SingleRow() };
        var available = ArmWithRow(
            selection,
            Row(EntityTypeCatalog.Format(GanttEntityType.CustomActivity), null),
            "MyStyle");
        Assert.True(GanttRibbon.GetCustomStyleRowVisible(StyleRow(1), available));
        Assert.True(GanttRibbon.GetCustomStyleRowVisible(StyleRow(2), available));
        Assert.False(GanttRibbon.GetCustomStyleRowVisible(StyleRow(3), available));
        Assert.True(GanttRibbon.GetCustomStyleRowEnabled(StyleRow(1), available));
    }

    /// <summary>
    /// R5.27 increment 3 positive control: a row inside the list assigns the key its index
    /// maps to, and a row past the count assigns nothing. The production setter runs the
    /// workbook command, so the seam records the key instead of writing a cell.
    /// </summary>
    [Fact]
    public void The_style_row_pick_assigns_the_mapped_key_and_refuses_an_index_past_the_count()
    {
        var selection = new TestSelectionIdentifier { Facts = SingleRow() };
        var service = new RecordingStyleService();
        ArmWithRow(
            service,
            selection,
            Row(EntityTypeCatalog.Format(GanttEntityType.CustomActivity), null),
            "Alpha", "Beta");

        GanttRibbon.OnCustomStyleRowPick(StyleRow(2), false, service);
        Assert.Equal(["Alpha"], service.Assigned);

        GanttRibbon.OnCustomStyleRowPick(StyleRow(3), false, service);
        Assert.Equal(["Alpha", "Beta"], service.Assigned);

        // sty4 is past None+Alpha+Beta: it names no registry item, so nothing is assigned.
        GanttRibbon.OnCustomStyleRowPick(StyleRow(4), false, service);
        Assert.Equal(["Alpha", "Beta"], service.Assigned);

        // An id outside the bank is refused by the same index guard.
        GanttRibbon.OnCustomStyleRowPick(
            StyleRow(RibbonControlIds.CustomStyleRowCount + 1), false, service);
        Assert.Equal(["Alpha", "Beta"], service.Assigned);
    }

    /// <summary>
    /// R5.29 increment A (R4.3.4): the check follows the active row's style through the
    /// one selected-index projection. One custom style means rows 1 and 2; the second
    /// custom style makes row 3 the pressed one and leaves every other row unpressed.
    /// </summary>
    [Fact]
    public void The_style_row_pressed_state_projects_the_active_style()
    {
        var selection = new TestSelectionIdentifier { Facts = SingleRow() };
        var service = ArmWithRow(
            selection,
            Row(EntityTypeCatalog.Format(GanttEntityType.CustomActivity), "Beta"),
            "Alpha", "Beta");

        Assert.False(GanttRibbon.GetCustomStyleRowPressed(StyleRow(1), service));
        Assert.False(GanttRibbon.GetCustomStyleRowPressed(StyleRow(2), service));
        Assert.True(GanttRibbon.GetCustomStyleRowPressed(StyleRow(3), service));
        Assert.False(GanttRibbon.GetCustomStyleRowPressed(StyleRow(4), service));
        Assert.False(GanttRibbon.GetCustomStyleRowPressed(
            StyleRow(RibbonControlIds.CustomStyleRowCount), service));
    }

    /// <summary>
    /// R5.29 increment A: without exactly one style-bearing body row the menu cannot claim
    /// a style for any cell, so no row is pressed — not even the <c>None</c> row.
    /// </summary>
    [Fact]
    public void The_style_row_pressed_state_is_false_when_the_selection_is_unavailable()
    {
        var selection = new TestSelectionIdentifier
        {
            Facts = new SelectionFacts(true, false, null, true, 0),
        };
        var service = ArmWithRow(
            selection,
            Row(EntityTypeCatalog.Format(GanttEntityType.CustomActivity), null),
            "MyStyle");

        Assert.False(service.IsCustomStyleMenuAvailable());
        Assert.False(GanttRibbon.GetCustomStyleRowPressed(StyleRow(1), service));
        Assert.False(GanttRibbon.GetCustomStyleRowPressed(StyleRow(2), service));
    }

    /// <summary>
    /// R5.29 increment A (R4.3.4): a blank key, a built-in preset and a deleted or renamed
    /// key all project to index 0, so <c>None</c> is the truth; with no user-created style
    /// the whole menu is unavailable and nothing is pressed.
    /// </summary>
    [Fact]
    public void The_style_row_pressed_state_falls_back_to_none_for_a_builtin_or_missing_key()
    {
        var selection = new TestSelectionIdentifier { Facts = SingleRow() };

        var blank = ArmWithRow(
            selection,
            Row(EntityTypeCatalog.Format(GanttEntityType.CustomActivity), null),
            "MyStyle");
        Assert.True(GanttRibbon.GetCustomStyleRowPressed(StyleRow(1), blank));
        Assert.False(GanttRibbon.GetCustomStyleRowPressed(StyleRow(2), blank));

        RibbonStateService.Reset();

        var builtIn = ArmWithRow(
            selection,
            Row(EntityTypeCatalog.Format(GanttEntityType.CustomActivity), BuiltInKey),
            "MyStyle");
        Assert.True(GanttRibbon.GetCustomStyleRowPressed(StyleRow(1), builtIn));
        Assert.False(GanttRibbon.GetCustomStyleRowPressed(StyleRow(2), builtIn));

        RibbonStateService.Reset();

        var missing = ArmWithRow(
            selection,
            Row(EntityTypeCatalog.Format(GanttEntityType.CustomActivity), "DeletedStyle"),
            "MyStyle");
        Assert.True(GanttRibbon.GetCustomStyleRowPressed(StyleRow(1), missing));
        Assert.False(GanttRibbon.GetCustomStyleRowPressed(StyleRow(2), missing));

        RibbonStateService.Reset();

        var noneOnly = ArmWithRow(
            selection,
            Row(EntityTypeCatalog.Format(GanttEntityType.CustomActivity), null));
        Assert.False(noneOnly.IsCustomStyleMenuAvailable());
        Assert.False(GanttRibbon.GetCustomStyleRowPressed(StyleRow(1), noneOnly));
    }

    /// <summary>
    /// R5.29 increment A (R4.3.4): the active style is the twenty-first user style or later,
    /// so it has no row in the fixed twenty-row bank. Nothing may claim it, including the
    /// <c>None</c> row.
    /// </summary>
    [Fact]
    public void The_style_row_pressed_state_matches_no_row_past_the_twentieth_style()
    {
        var selection = new TestSelectionIdentifier { Facts = SingleRow() };
        string[] keys = [.. Enumerable.Range(1, RibbonControlIds.CustomStyleRowCount + 1)
            .Select(index => "S" + index.ToString(CultureInfo.InvariantCulture))];
        var service = ArmWithRow(
            selection,
            Row(
                EntityTypeCatalog.Format(GanttEntityType.CustomActivity),
                keys[RibbonControlIds.CustomStyleRowCount]),
            keys);

        Assert.Equal(RibbonControlIds.CustomStyleRowCount + 1, service.GetCustomStyleSelectedIndex());
        for (var row = 1; row <= RibbonControlIds.CustomStyleRowCount; row++)
        {
            Assert.False(GanttRibbon.GetCustomStyleRowPressed(StyleRow(row), service));
        }
    }

    /// <summary>
    /// R5.29 increment A boundary (increment A-B review, finding 3): with exactly twenty user
    /// styles the bank is full — every one of the twenty rows names a real entry, the
    /// twentieth row is enabled, and it presses for the style it carries, the nineteenth
    /// (index 19). The past-the-bank fact above covers the twenty-first style.
    /// </summary>
    [Fact]
    public void At_exactly_twenty_styles_every_row_resolves_and_the_twentieth_row_presses()
    {
        var selection = new TestSelectionIdentifier { Facts = SingleRow() };
        string[] keys = [.. Enumerable.Range(1, RibbonControlIds.CustomStyleRowCount)
            .Select(index => "S" + index.ToString(CultureInfo.InvariantCulture))];
        var service = ArmWithRow(
            selection,
            Row(EntityTypeCatalog.Format(GanttEntityType.CustomActivity), "S19"),
            keys);

        for (var row = 1; row <= RibbonControlIds.CustomStyleRowCount; row++)
        {
            string expected = row == 1
                ? RibbonDropdownProjection.NoneLabel
                : "S" + (row - 1).ToString(CultureInfo.InvariantCulture);
            Assert.Equal(expected, GanttRibbon.GetCustomStyleRowLabel(StyleRow(row), service));
        }

        Assert.True(GanttRibbon.GetCustomStyleRowEnabled(
            StyleRow(RibbonControlIds.CustomStyleRowCount), service));
        Assert.True(GanttRibbon.GetCustomStyleRowPressed(
            StyleRow(RibbonControlIds.CustomStyleRowCount), service));
    }

    /// <summary>
    /// R5.29 increment A: a toggleButton reports the state it has just moved to, so clicking
    /// the already-pressed row reports false. The handler ignores the argument and still
    /// assigns the row's style rather than clearing the cell.
    /// </summary>
    [Fact]
    public void The_style_row_action_ignores_the_toggle_state_and_still_assigns()
    {
        var selection = new TestSelectionIdentifier { Facts = SingleRow() };
        var service = new RecordingStyleService();
        ArmWithRow(
            service,
            selection,
            Row(EntityTypeCatalog.Format(GanttEntityType.CustomActivity), "Alpha"),
            "Alpha", "Beta");

        GanttRibbon.OnCustomStyleRowPick(StyleRow(2), false, service);
        GanttRibbon.OnCustomStyleRowPick(StyleRow(2), true, service);

        Assert.Equal(["Alpha", "Alpha"], service.Assigned);
    }

    /// <summary>The menu row for a 1-based <c>styN</c> id.</summary>
    private static IRibbonControl StyleRow(int row)
    {
        var control = new Mock<IRibbonControl>();
        control.SetupGet(item => item.Id)
            .Returns(RibbonControlIds.CustomStyleRowPrefix + row.ToString(CultureInfo.InvariantCulture));
        return control.Object;
    }

    /// <summary>
    /// Records the style key the row-pick handler assigns, so the routing fact needs no
    /// Excel session: the production body runs the workbook command, which has no seam.
    /// </summary>
    private sealed class RecordingStyleService : RibbonStateService
    {
        internal List<string?> Assigned { get; } = [];

        internal override void SetCustomStyleKey(string? styleKey) => Assigned.Add(styleKey);
    }

    private static readonly GanttChartRef Chart =
        new(GanttChartId.Default, GanttWorkbookContract.GanttSheetLabel, GanttTableSchema.TableName);

    [Fact]
    public void The_command_refuses_a_non_single_row_selection_before_the_mutator_runs()
    {
        // Ruling 1 at execution time: the ribbon gate may have been stale, so
        // the command re-reads the selection and refuses before the write.
        var mutator = new Mock<IStyleKeyMutator>();
        var selection = new Mock<ISelectionIdentifier>();
        selection.Setup(item => item.Identify())
            .Returns(new SelectionFacts(true, false, null, true, 0));
        var presented = new List<string>();

        SetStyleKeyCommand.Run(mutator.Object, selection.Object, presented.Add, "MyStyle", Chart);

        mutator.Verify(item => item.SetStyleKey(It.IsAny<GanttChartRef>(), It.IsAny<string>()), Times.Never);
        Assert.Single(presented);
        Assert.Contains("data row", presented[0], StringComparison.Ordinal);
    }

    /// <summary>The active chart reaches the style-key mutator (duplicated-chart edit).</summary>
    [Fact]
    public void The_active_chart_reaches_the_style_key_mutator()
    {
        GanttChartRef chart = new(GanttChartId.New(), "Gantt Data (2)", "tblGanttData_2");
        var mutator = new Mock<IStyleKeyMutator>();
        mutator.Setup(item => item.SetStyleKey(It.IsAny<GanttChartRef>(), "MyStyle"))
            .Returns(StyleKeyMutationOutcome.Ok(1, 1));
        var selection = new Mock<ISelectionIdentifier>();
        selection.Setup(item => item.Identify()).Returns(SingleRow());

        SetStyleKeyCommand.Run(mutator.Object, selection.Object, _ => { }, "MyStyle", chart);

        mutator.Verify(item => item.SetStyleKey(chart, "MyStyle"), Times.Once);
    }

    [Fact]
    public void The_command_silence_on_success()
    {
        var mutator = new Mock<IStyleKeyMutator>();
        mutator.Setup(item => item.SetStyleKey(Chart, "MyStyle"))
            .Returns(StyleKeyMutationOutcome.Ok(1, 1));
        var selection = new Mock<ISelectionIdentifier>();
        selection.Setup(item => item.Identify()).Returns(SingleRow());
        var presented = new List<string>();

        SetStyleKeyCommand.Run(mutator.Object, selection.Object, presented.Add, "MyStyle", Chart);

        mutator.Verify(item => item.SetStyleKey(Chart, "MyStyle"), Times.Once);
        Assert.Empty(presented);
    }

    [Fact]
    public void The_command_presents_the_translated_refusal()
    {
        var mutator = new Mock<IStyleKeyMutator>();
        mutator.Setup(item => item.SetStyleKey(It.IsAny<GanttChartRef>(), It.IsAny<string>()))
            .Returns(StyleKeyMutationOutcome.Refused(
                StyleKeyMutationRefusalReason.TypeNotCustomStyled, 2));
        var selection = new Mock<ISelectionIdentifier>();
        selection.Setup(item => item.Identify()).Returns(SingleRow());
        var presented = new List<string>();

        SetStyleKeyCommand.Run(mutator.Object, selection.Object, presented.Add, "MyStyle", Chart);

        var message = Assert.Single(presented);
        Assert.StartsWith("Row 2 ", message, StringComparison.Ordinal);
        Assert.Contains("Custom Activity and Custom Milestone", message, StringComparison.Ordinal);
    }

    [Fact]
    public void A_throwing_presenter_does_not_escape_the_command()
    {
        var mutator = new Mock<IStyleKeyMutator>();
        mutator.Setup(item => item.SetStyleKey(It.IsAny<GanttChartRef>(), It.IsAny<string>()))
            .Returns(StyleKeyMutationOutcome.Refused(StyleKeyMutationRefusalReason.WriteFailed, 1));
        var selection = new Mock<ISelectionIdentifier>();
        selection.Setup(item => item.Identify()).Returns(SingleRow());

        var exception = Record.Exception(() => SetStyleKeyCommand.Run(
            mutator.Object,
            selection.Object,
            _ => throw new InvalidOperationException("dialog refused"),
            "MyStyle", Chart));

        Assert.Null(exception);
    }
}
