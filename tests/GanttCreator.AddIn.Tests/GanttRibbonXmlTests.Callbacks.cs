using System.Reflection;
using System.Runtime.InteropServices;
using System.Xml.Linq;
using ExcelDna.Integration.CustomUI;
using GanttCreator.Core;
using static GanttCreator.AddIn.Tests.RibbonTestSupport;

// CA2000: test fixtures are deliberately not disposed — the code under test
// (GanttRibbon) does not own disposable resources, and these are plain strings
// / reflection results. Scoped to this file.
#pragma warning disable CA2000

namespace GanttCreator.AddIn.Tests;
// This partial file's facts belong to GanttRibbonXmlTests, which joins the
// diagnostics-service collection (declared on the primary file); the file name
// marker keeps RibbonTestCollectionGuardTests satisfied for this half too.
public sealed partial class GanttRibbonXmlTests
{
    [Fact]
    public void The_columns_control_is_a_split_button_whose_menu_rows_are_the_columns()
    {
        // R5.22/ADR-0065 D3: ONE split button. The primary toggles all six; the menu keeps
        // the per-column toggles. Office 2010's CT_SplitButton puts the primary `button`
        // first and the `menu` second, and the parent carries `size`/`getEnabled`.
        string xml = Ribbon.GetCustomUI(WorkbookRibbonId)!;
        XDocument doc = XDocument.Parse(xml);
        XNamespace ns = NamespaceCustomUI2010;

        XElement split = Assert.Single(
            doc.Descendants(ns + "splitButton"),
            element => element.Attribute("id")?.Value == RibbonControlIds.ColumnsSplitButton);

        Assert.Equal("large", split.Attribute("size")?.Value);
        Assert.NotNull(split.Attribute("getEnabled"));

        // The child order is part of the schema: button (or toggleButton) then menu.
        Assert.Equal(
            ["button", "menu"],
            split.Elements().Select(element => element.Name.LocalName));

        XElement primary = Assert.Single(split.Elements(ns + "button"));
        Assert.Equal(RibbonControlIds.ColumnVisibilityAll, primary.Attribute("id")?.Value);
        Assert.Equal("GetColumnVisibilityAllLabel", primary.Attribute("getLabel")?.Value);
        Assert.Equal("GetGlyph", primary.Attribute("getImage")?.Value);
        Assert.Equal("OnColumnVisibilityToggleAll", primary.Attribute("onAction")?.Value);

        // The menu is the drop-down, not a ribbon control: no size and no second gate.
        XElement menu = Assert.Single(split.Elements(ns + "menu"));
        Assert.Equal(RibbonControlIds.ColumnsMenu, menu.Attribute("id")?.Value);
        Assert.Null(menu.Attribute("size"));
        Assert.Null(menu.Attribute("getEnabled"));

        string[] expected =
        [
            .. GanttColumnVisibility.ToggleableColumnNames
                .Select(name => RibbonControlIds.ColumnItemPrefix + GanttColumnVisibility.RibbonItemId(name)),
        ];
        Assert.Equal(
            expected,
            menu.Elements(ns + "button").Select(element => element.Attribute("id")!.Value));

        Assert.All(
            menu.Elements(ns + "button"),
            row =>
            {
                Assert.Equal("GetColumnVisibilityLabel", row.Attribute("getLabel")?.Value);
                Assert.Equal("GetColumnVisibilityImage", row.Attribute("getImage")?.Value);
                Assert.Equal("OnColumnVisibilityToggle", row.Attribute("onAction")?.Value);
            });

        // The old combo is gone: a leftover dropDown would render beside the split button.
        Assert.DoesNotContain(
            doc.Descendants(ns + "dropDown"),
            element => element.Attribute("id")?.Value == "ddnColumnVisibility");
    }

    [Fact]
    public void The_duration_control_is_a_split_button_with_two_toggles_and_the_settings_row()
    {
        // R5.25: the primary names and toggles the mode; the menu holds the two mutually
        // exclusive mode toggles and the Work day settings row. The child order is the
        // Office 2010 schema's: button first, then menu.
        string xml = Ribbon.GetCustomUI(WorkbookRibbonId)!;
        XDocument doc = XDocument.Parse(xml);
        XNamespace ns = NamespaceCustomUI2010;

        XElement split = Assert.Single(
            doc.Descendants(ns + "splitButton"),
            element => element.Attribute("id")?.Value == RibbonControlIds.DurationModeSplit);

        Assert.Equal("large", split.Attribute("size")?.Value);
        Assert.NotNull(split.Attribute("getEnabled"));
        Assert.Equal(
            ["button", "menu"],
            split.Elements().Select(element => element.Name.LocalName));

        XElement primary = Assert.Single(split.Elements(ns + "button"));
        Assert.Equal(RibbonControlIds.DurationModePrimary, primary.Attribute("id")?.Value);
        Assert.Equal("GetDurationModeLabel", primary.Attribute("getLabel")?.Value);
        // RibbonX rejects 'label' and 'getLabel' on the same element (live error
        // 0x80004005, line 182). The dynamic label is the only one allowed here.
        Assert.Null(primary.Attribute("label"));
        Assert.Equal("GetGlyph", primary.Attribute("getImage")?.Value);
        Assert.Equal("OnDurationModePrimaryClick", primary.Attribute("onAction")?.Value);

        XElement menu = Assert.Single(split.Elements(ns + "menu"));
        Assert.Equal(RibbonControlIds.DurationModeMenu, menu.Attribute("id")?.Value);
        Assert.Null(menu.Attribute("getEnabled"));
        Assert.Equal(
            ["toggleButton", "toggleButton", "button"],
            menu.Elements().Select(element => element.Name.LocalName));
        Assert.Equal(
            [
                RibbonControlIds.DurationModeCalendar,
                RibbonControlIds.DurationModeWorking,
                RibbonControlIds.WorkdaySettings,
            ],
            menu.Elements().Select(element => element.Attribute("id")!.Value));

        Assert.All(
            menu.Elements(ns + "toggleButton"),
            row =>
            {
                Assert.Equal("OnDurationModeClick", row.Attribute("onAction")?.Value);
                Assert.NotNull(row.Attribute("getPressed"));
            });
        Assert.Equal(
            "OnWorkdaySettingsClick",
            menu.Elements(ns + "button").Single().Attribute("onAction")?.Value);
    }

    [Fact]
    public void The_columns_split_button_carries_the_single_gate()
    {
        // A splitButton is the ribbon control now, so its getEnabled is the one gate; the
        // primary and the menu rows inherit it. The broader gated-control pin queries only
        // buttons/dropdowns/editBoxes/menus, so this fact owns the splitButton placement.
        string xml = Ribbon.GetCustomUI(WorkbookRibbonId)!;
        XDocument doc = XDocument.Parse(xml);
        XNamespace ns = NamespaceCustomUI2010;

        XElement split = Assert.Single(
            doc.Descendants(ns + "splitButton"),
            element => element.Attribute("id")?.Value == RibbonControlIds.ColumnsSplitButton);

        _ = Assert.Single(split.Attributes("getEnabled"));
        Assert.Null(split.Elements(ns + "menu").Single().Attribute("getEnabled"));
    }

    [Fact]
    public void Ribbon_declares_getEnabled_on_each_control_exactly_once()
    {
        // Each gated control declares getEnabled exactly once: a duplicated
        // attribute on one control would make the count above pass while the
        // ribbon rendered with a duplicate callback.
        string xml = Ribbon.GetCustomUI(WorkbookRibbonId)!;
        XDocument doc = XDocument.Parse(xml);
        XNamespace ns = NamespaceCustomUI2010;

        foreach (string id in new[]
        {
            RibbonControlIds.ColumnsSplitButton,
            RibbonControlIds.Diagnostics,
            RibbonControlIds.OpenLog,
            RibbonControlIds.InitialiseSheet,
            RibbonControlIds.ValidateSheet,
            RibbonControlIds.RepairConfig,
            RibbonControlIds.AddActivity,
            RibbonControlIds.AddMilestone,
            RibbonControlIds.AddDelineator,
            RibbonControlIds.PromoteToParent,
            RibbonControlIds.DemoteToChild,
            RibbonControlIds.MoveUp,
            RibbonControlIds.MoveDown,
            RibbonControlIds.RefreshSheet,
            RibbonControlIds.ThemeSettings,
            // R5.27 increment 3: the theme split is gated too. R5.28 increment 5 (D3)
            // removed the duplicate dialog row, so it is no longer named here.
            RibbonControlIds.ThemeSettingsSplit,
            RibbonControlIds.ChartTitle,
            RibbonControlIds.PlotStartDate,
            RibbonControlIds.PlotFinishDate,
            RibbonControlIds.PlotTimeScale,
            // R5.27 increment 3: the two split containers and their primaries are gated
            // too. The preset menu rows are plain buttons with no getEnabled, and the
            // retired size/margin edit boxes went with the read-only labelControls.
            RibbonControlIds.MarginSplit,
            RibbonControlIds.MarginSetup,
            RibbonControlIds.SizeSplit,
            RibbonControlIds.SizeSetup,
        })
        {
            var matches = doc.Descendants(ns + "button")
                .Concat(doc.Descendants(ns + "splitButton"))
                .Concat(doc.Descendants(ns + "dropDown"))
                .Concat(doc.Descendants(ns + "editBox"))
                .Where(b => b.Attribute("id")?.Value == id)
                .Select(b => b.Attribute("getEnabled"))
                .Count(attr => attr is not null);

            Assert.Equal(1, matches);
        }
    }

    [Fact]
    public void Ribbon_buttons_are_served_by_the_themed_glyph_callback()
    {
        // imageMso fails silently on unknown IDs (no error, no log): the
        // Diagnostics button showed no icon with imageMso="Information",
        // which is absent from the Office 2010 Icons Gallery workbook
        // (customUI14.xml: 7344 unique IDs, no "Information"). Pin
        // evidence-backed IDs so a typo regresses to a failing test
        // instead of a silently missing icon.
        //
        // Two bases, both required in practice: the ID must be present in
        // the Office 2010 Icons Gallery (Office2010IconsGallery.docx, whose
        // embedded customUI14.xml lists 7344 unique imageMso IDs) and name a
        // command in the Excel idMso table of [MS-CUSTOMUI]-250218
        // (`.microsoft/` reference, git-ignored).
        // imageMso="OfficeDiagnostics" was a valid gallery ID but absent
        // from the Excel table and rendered nothing in F5. FileOpen and Help
        // satisfy both and render (Help glyph confirmed by a human operator
        // in F5, 2026-09-16).
        //
        // TableInsertExcel satisfies both: present in the gallery, and the
        // Excel idMso row idMso=TableInsertExcel, control=button,
        // label="Table" — the Excel Insert-Table command, the semantically
        // exact match for "Initialise sheet", which creates tblGanttData.
        // Note the id is TableInsertExcel, not its UI label "Table", which
        // is itself absent from the gallery. The gallery check is validated
        // against the four documented outcomes that file reproduces
        // (Information absent, OfficeDiagnostics present, Help present,
        // FileOpen present). Evidence and the remaining F5 glyph step:
        // docs/work-items/R2.2-initialise-sheet.md decision D8.
        //
        // The four preset buttons use the orientation icons (the user's
        // mapping: A4 portrait/4:3 -> portrait glyph, A4 landscape/16:9 ->
        // landscape glyph). Both IDs satisfy the two bases: the gallery
        // lists them as button entries (customUI14.xml: imageMso=
        // PageOrientationPortrait / PageOrientationLandscape), and the
        // Excel idMso table rows are idMso=PageOrientationPortrait,
        // control=toggleButton, label="Portrait" and idMso=
        // PageOrientationLandscape, control=toggleButton, label=
        // "Landscape". The icon is what imageMso borrows, so a
        // toggleButton id is valid on a button element — the gallery
        // itself renders these on <button>. The previous values failed
        // this test's protocol: "Presentation" is absent from the gallery
        // entirely (0 occurrences; Excel reported "Unknown Office control
        // ID: Presentation" at load), and "PageSetup" is gallery-present
        // but absent from the Excel idMso table — the OfficeDiagnostics
        // failure mode. The orientation IDs replace both, satisfy the
        // two bases, and are orientation-specific.
        string xml = Ribbon.GetCustomUI(WorkbookRibbonId)!;
        XDocument doc = XDocument.Parse(xml);
        XNamespace ns = NamespaceCustomUI2010;

        string? ImageCallback(string id) =>
            doc.Descendants(ns + "button")
                .First(b => b.Attribute("id")?.Value == id)
                .Attribute("getImage")?.Value;

        // R5.19: every control-level action names the one themed callback. What each id
        // then resolves — a Lucide slug at a declared size, present in both palettes — is
        // pinned once in RibbonGlyphAssetsTests against the generated catalogue, so this
        // test owns the wiring rather than a second copy of the map.
        foreach (string id in new[]
                 {
                     RibbonControlIds.Diagnostics,
                     RibbonControlIds.OpenLog,
                     RibbonControlIds.InitialiseSheet,
                     RibbonControlIds.RepairConfig,
                     RibbonControlIds.ValidateSheet,
                     RibbonControlIds.Remove,
                     RibbonControlIds.UndoPaste,
                     RibbonControlIds.PromoteToParent,
                     RibbonControlIds.DemoteToChild,
                     RibbonControlIds.MoveUp,
                     RibbonControlIds.MoveDown,
                     RibbonControlIds.ExpandAllGroups,
                     RibbonControlIds.CollapseAllGroups,
                     RibbonControlIds.ThemeSettings,
                     RibbonControlIds.ChartTitle,
                     RibbonControlIds.RefreshSheet,
                     RibbonControlIds.Warnings,
                     RibbonControlIds.DuplicateChart,
                 })
        {
            Assert.Equal("GetGlyph", ImageCallback(id));
        }

        // The three add primaries show a glyph that follows the label beside it, so they
        // name their own callback; RibbonGlyphAssetsTests pins that pairing and the slugs.
        foreach (string id in new[]
                 {
                     RibbonControlIds.AddActivity,
                     RibbonControlIds.AddMilestone,
                     RibbonControlIds.AddDelineator,
                 })
        {
            Assert.Equal("GetAddEntityPrimaryImage", ImageCallback(id));
        }

        // The migration is complete only when no control still falls back to a gallery id.
        Assert.DoesNotContain(
            doc.Descendants(ns + "button"),
            button => button.Attribute("imageMso") is not null);
    }

    [Fact]
    public void Control_level_glyphs_are_unique_except_the_plot_date_calendar_pair()
    {
        // R5.16a D4 still holds: two different actions must not look the same. Menu rows
        // are exempt, because a dropdown legitimately repeats a family glyph and the row
        // label carries the variant. The comparison runs on the generated catalogue, so it
        // measures the glyph actually served rather than the attribute in the XML.
        //
        // R5.1a owner ruling: the two plot-date calendar buttons deliberately share one
        // glyph. The label column and the supertip name the end, and sharing the asset is
        // what keeps one decode for both. It is the ONLY allowed duplicate, pinned by the
        // single-duplicate assertion below rather than by dropping the rule.
        string xml = Ribbon.GetCustomUI(WorkbookRibbonId)!;
        XDocument doc = XDocument.Parse(xml);
        XNamespace ns = NamespaceCustomUI2010;

        (string Id, string Glyph)[] controls =
        [
            .. doc.Descendants(ns + "button")
                .Where(button => !button.Ancestors(ns + "menu").Any())
                .Select(button => (
                    Id: button.Attribute("id")?.Value,
                    Glyph: button.Attribute("id")?.Value is string id
                        && RibbonGlyphCatalog.TryGet(id, out RibbonGlyphCatalog.Entry entry)
                            ? entry.Glyph
                            : null))
                .Where(pair => pair.Id is not null && pair.Glyph is not null)
                .Select(pair => (pair.Id!, pair.Glyph!)),
        ];

        Assert.NotEmpty(controls);

        string[] expectedShared =
        [
            .. new[] { RibbonControlIds.PlotFinishCalendar, RibbonControlIds.PlotStartCalendar }
                .OrderBy(id => id, StringComparer.Ordinal),
        ];

        List<string[]> duplicates =
        [
            .. controls
                .GroupBy(pair => pair.Glyph, StringComparer.Ordinal)
                .Where(group => group.Count() > 1)
                .Select(group => group.Select(pair => pair.Id).OrderBy(id => id, StringComparer.Ordinal).ToArray()),
        ];

        Assert.Single(duplicates);
        Assert.Equal(expectedShared, duplicates[0]);
    }

    [Fact]
    public void Every_actionable_control_carries_a_unique_keytip_and_accessible_description()
    {
        // R5.9 D1/D2: every actionable control is reachable by keyboard and
        // announced by a screen reader. Excel ignores an unknown or duplicate
        // keytip silently, so presence and uniqueness are pinned here rather
        // than left to a live review.
        string xml = Ribbon.GetCustomUI(WorkbookRibbonId)!;
        XDocument doc = XDocument.Parse(xml);

        // R5.25 review: toggleButton joins the query. It was omitted, so the duplicate
        // keytip between a menu toggle and a top-level button went unreported.
        List<XElement> actionable = [.. doc.Descendants()
            .Where(element => element.Name.LocalName is "button" or "toggleButton" or "dropDown" or "checkBox" or "editBox")];
        Assert.NotEmpty(actionable);

        foreach (XElement control in actionable)
        {
            string id = control.Attribute("id")?.Value ?? "(missing id)";
            Assert.False(
                string.IsNullOrWhiteSpace(control.Attribute("keytip")?.Value),
                $"{id} declares no keytip.");
            Assert.False(
                string.IsNullOrWhiteSpace(control.Attribute("screentip")?.Value),
                $"{id} declares no screentip.");
            Assert.False(
                string.IsNullOrWhiteSpace(control.Attribute("supertip")?.Value),
                $"{id} declares no supertip.");
            Assert.InRange(control.Attribute("keytip")!.Value.Length, 1, 3);
        }

        string[] keytips = [.. actionable.Select(control => control.Attribute("keytip")!.Value)];
        Assert.Equal(keytips.Length, keytips.Distinct(StringComparer.OrdinalIgnoreCase).Count());
    }

    [Fact]
    public void Every_button_and_unlabelled_dropdown_carries_a_visible_label()
    {
        // The visible label is the control's accessible name; the screentip and
        // supertip are its description. A button without a label is announced
        // as an unnamed button, and a dropdown without a companion
        // labelControl would have no visible name at all.
        string xml = Ribbon.GetCustomUI(WorkbookRibbonId)!;
        XDocument doc = XDocument.Parse(xml);
        XNamespace ns = NamespaceCustomUI2010;

        // R5.16: a menu item's visible label may be projected through getLabel
        // from the catalogue, so a static label is no longer the only source.
        Assert.Empty(ButtonsMissingVisibleLabel(xml));

        foreach (XElement dropdown in doc.Descendants(ns + "dropDown"))
        {
            string? id = dropdown.Attribute("id")?.Value;
            string? companionId = id is null ? null : "lbl" + id["ddn".Length..];
            bool hasCompanionLabel = companionId is not null
                && doc.Descendants(ns + "labelControl")
                    .Any(label => label.Attribute("id")?.Value == companionId);
            Assert.True(
                !string.IsNullOrWhiteSpace(dropdown.Attribute("label")?.Value) || hasCompanionLabel,
                $"Dropdown {id} has neither a label nor a companion labelControl.");
        }
    }
    [Fact]
    public void The_visible_label_validator_flags_a_button_with_neither_label_nor_getLabel()
    {
        const string xml = """
            <customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui">
              <ribbon><tabs><tab id="tab"><group id="grp">
                <button id="btnLabelled" label="Labelled" keytip="L"/>
                <button id="btnProjected" getLabel="GetEntityMenuLabel" keytip="P"/>
                <button id="btnBare" keytip="B"/>
              </group></tab></tabs></ribbon>
            </customUI>
            """;

        Assert.Equal(["btnBare"], ButtonsMissingVisibleLabel(xml));
    }

    [Fact]
    public void Entity_menu_labels_are_projected_from_the_catalogue()
    {
        Assert.Equal("As-Planned Activity", GanttRibbon.GetEntityMenuLabel("entAsPlannedActivity"));
        Assert.Equal("Critical Interval", GanttRibbon.GetEntityMenuLabel("entCriticalInterval"));
        Assert.Equal("Delineator", GanttRibbon.GetEntityMenuLabel("entDelineator"));

        // Unknown, non-prefixed, and absent ids project to empty, never a throw.
        Assert.Equal(string.Empty, GanttRibbon.GetEntityMenuLabel("entNotAType"));
        Assert.Equal(string.Empty, GanttRibbon.GetEntityMenuLabel(RibbonControlIds.Remove));
        Assert.Equal(string.Empty, GanttRibbon.GetEntityMenuLabel(null));
    }

    [Fact]
    public void Entity_menu_ids_require_an_exact_catalogue_name()
    {
        // A numeric or combined enum value must not smuggle in a type.
        Assert.False(GanttRibbon.TryParseEntityMenuId("ent1", out _));
        Assert.False(GanttRibbon.TryParseEntityMenuId("ent", out _));
        Assert.False(GanttRibbon.TryParseEntityMenuId("entAsPlannedActivityX", out _));
        Assert.False(GanttRibbon.TryParseEntityMenuId(null, out _));

        Assert.True(GanttRibbon.TryParseEntityMenuId("entAsPlannedActivity", out GanttEntityType type));
        Assert.Equal(GanttEntityType.AsPlannedActivity, type);
    }

    [Fact]
    public void The_three_entity_menus_partition_the_catalogue()
    {
        XDocument doc = XDocument.Parse(Ribbon.GetCustomUI(WorkbookRibbonId)!);
        XNamespace ns = NamespaceCustomUI2010;

        List<GanttEntityType> Types(string menuId) =>
        [
            .. doc.Descendants(ns + "menu")
                .Single(menu => (string?)menu.Attribute("id") == menuId)
                .Elements(ns + "button")
                .Select(button =>
                {
                    Assert.True(GanttRibbon.TryParseEntityMenuId(
                        (string?)button.Attribute("id"), out GanttEntityType type));
                    return type;
                }),
        ];

        List<GanttEntityType> activities = Types(RibbonControlIds.AddActivityMenu);
        List<GanttEntityType> milestones = Types(RibbonControlIds.AddMilestoneMenu);
        List<GanttEntityType> elements = Types(RibbonControlIds.AddElementsMenu);

        Assert.Equal(
            Enum.GetValues<GanttEntityType>()
                .Where(type => EntityTypeCatalog.GetDefinition(type)?.Kind == EntityKind.Span)
                .Order(),
            activities.Order());
        Assert.Equal(
            Enum.GetValues<GanttEntityType>()
                .Where(type => EntityTypeCatalog.GetDefinition(type)?.Kind == EntityKind.Milestone)
                .Order(),
            milestones.Order());
        Assert.Equal(
            new[] { GanttEntityType.Delineator, GanttEntityType.Spacer, GanttEntityType.Splitter }.Order(),
            elements.Order());

        List<GanttEntityType> union = [.. activities, .. milestones, .. elements];
        Assert.Equal(EntityTypeCatalog.TypeCount, union.Distinct().Count());
        Assert.Equal(EntityTypeCatalog.TypeCount, union.Count);
    }

    [Fact]
    public void Ribbon_help_text_is_offline_only()
    {
        // R5.9 D3 / the offline invariant: no network link may appear in the
        // ribbon help text. A supertip is local text; a URL would be a hidden
        // network dependency. The XML namespace itself is excluded by reading
        // attribute values only.
        string xml = Ribbon.GetCustomUI(WorkbookRibbonId)!;
        XDocument doc = XDocument.Parse(xml);

        foreach (XElement element in doc.Descendants())
        {
            foreach (string attributeName in new[] { "keytip", "screentip", "supertip", "label" })
            {
                string? value = element.Attribute(attributeName)?.Value;
                if (value is null)
                {
                    continue;
                }

                Assert.DoesNotContain("http://", value, StringComparison.OrdinalIgnoreCase);
                Assert.DoesNotContain("https://", value, StringComparison.OrdinalIgnoreCase);
            }
        }
    }

    /// <summary>
    /// The Plot Area group owns no Apply control: the Apply-button
    /// contract is replaced by per-end persistence, and the ribbon state
    /// does not consult an obsolete control ID.
    /// </summary>
    [Fact]
    public void PlotArea_group_has_no_apply_button()
    {
        string xml = Ribbon.GetCustomUI(WorkbookRibbonId)!;
        XDocument doc = XDocument.Parse(xml);
        XNamespace ns = NamespaceCustomUI2010;

        var buttonIds = doc.Descendants(ns + "button")
            .Select(button => button.Attribute("id")?.Value)
            .ToList();

        Assert.DoesNotContain("btnApplyPlotSettings", buttonIds, StringComparer.Ordinal);
        Assert.DoesNotContain("btnPlotSettingsAuto", buttonIds, StringComparer.Ordinal);
        Assert.DoesNotContain("btnPlotSettingsExplicit", buttonIds, StringComparer.Ordinal);
    }

    // ---------------------------------------------------------------------
    // R8.8 — the Export group's action surface.
    // ---------------------------------------------------------------------

    /// <summary>
    /// R8.8 (owner ruling 2026-11-23): the Export group carries the three actions and no
    /// width input. The width/unit/preset/preview surface is withdrawn, so an edit box,
    /// dropdown or preview label reappearing here fails this pin.
    /// </summary>
    [Fact]
    public void The_export_group_carries_the_actions_and_no_width_input()
    {
        XDocument doc = XDocument.Parse(Ribbon.GetCustomUI(WorkbookRibbonId)!);
        XNamespace ns = NamespaceCustomUI2010;
        XElement group = doc.Descendants(ns + "group")
            .Single(element => (string?)element.Attribute("id") == RibbonControlIds.ExportGroup);

        Assert.Empty(group.Descendants(ns + "editBox"));
        Assert.Empty(group.Descendants(ns + "dropDown"));
        Assert.Empty(group.Descendants(ns + "labelControl"));

        XElement export = group.Descendants(ns + "button")
            .Single(element => (string?)element.Attribute("id") == RibbonControlIds.ExportPng);
        Assert.Equal("OnExportPngClick", (string?)export.Attribute("onAction"));
        Assert.Equal("GetEnabled", (string?)export.Attribute("getEnabled"));
    }

    /// <summary>
    /// R8.8: the Export PNG action is a split button whose menu carries the two radio-style
    /// target toggles, each wired to its pressed getter and the shared onAction, and whose
    /// main button's label states the current target.
    /// </summary>
    [Fact]
    public void The_export_png_action_is_a_split_button_with_a_target_menu()
    {
        XDocument doc = XDocument.Parse(Ribbon.GetCustomUI(WorkbookRibbonId)!);
        XNamespace ns = NamespaceCustomUI2010;
        XElement split = doc.Descendants(ns + "splitButton")
            .Single(element => (string?)element.Attribute("id") == RibbonControlIds.ExportPngSplit);

        XElement primary = split.Descendants(ns + "button")
            .Single(element => (string?)element.Attribute("id") == RibbonControlIds.ExportPng);
        Assert.Equal("GetExportPngLabel", (string?)primary.Attribute("getLabel"));
        Assert.Equal("OnExportPngClick", (string?)primary.Attribute("onAction"));

        XElement clipboard = split.Descendants(ns + "toggleButton")
            .Single(element => (string?)element.Attribute("id") == RibbonControlIds.ExportPngTargetClipboard);
        Assert.Equal("GetExportPngClipboardPressed", (string?)clipboard.Attribute("getPressed"));
        Assert.Equal("OnExportPngTargetClick", (string?)clipboard.Attribute("onAction"));

        XElement file = split.Descendants(ns + "toggleButton")
            .Single(element => (string?)element.Attribute("id") == RibbonControlIds.ExportPngTargetFile);
        Assert.Equal("GetExportPngFilePressed", (string?)file.Attribute("getPressed"));
        Assert.Equal("OnExportPngTargetClick", (string?)file.Attribute("onAction"));
    }
}
