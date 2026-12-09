using System.Xml.Linq;
using ExcelDna.Integration.CustomUI;
using GanttCreator.Core;

namespace GanttCreator.AddIn.Tests;

/// <summary>
/// The asset half of the glyph contract: every catalogued control has a picture in all
/// palettes at its declared size, and nothing on the path throws.
/// </summary>
// Shares the diagnostics-service collection: this class drives product callbacks that
// resolve the process-wide CommandBoundary/DiagnosticsService singletons at call time, so
// running it beside the host-lifecycle tests injects technical records into their logs.
[Collection("diagnostics-service")]
public sealed class RibbonGlyphAssetsTests
{
    private const string _workbookRibbonId = "Microsoft.Excel.Workbook";

    private static readonly XNamespace _customUiNamespace =
        "http://schemas.microsoft.com/office/2009/07/customui";

    private static readonly RibbonGlyphPalette[] _palettes =
    [
        RibbonGlyphPalette.Light,
        RibbonGlyphPalette.Dark,
        RibbonGlyphPalette.DarkGray,
    ];

    [Fact]
    public void The_suffix_names_the_slug_the_palette_and_the_size()
    {
        Assert.Equal(
            "refresh-chart-light-32.png",
            RibbonGlyphAssets.Suffix("refresh-chart", RibbonGlyphPalette.Light, 32));

        Assert.Equal(
            "refresh-chart-dark-16.png",
            RibbonGlyphAssets.Suffix("refresh-chart", RibbonGlyphPalette.Dark, 16));

        Assert.Equal(
            "refresh-chart-darkgray-32.png",
            RibbonGlyphAssets.Suffix("refresh-chart", RibbonGlyphPalette.DarkGray, 32));
    }

    [Fact]
    public void A_null_slug_is_refused() =>
        Assert.Throws<ArgumentNullException>(
            () => RibbonGlyphAssets.Suffix(null!, RibbonGlyphPalette.Light, 16));

    [Theory]
    [InlineData("")]
    [InlineData("   ")]
    public void A_blank_slug_is_refused(string slug) =>
        Assert.Throws<ArgumentException>(
            () => RibbonGlyphAssets.Suffix(slug, RibbonGlyphPalette.Light, 16));

    [Fact]
    public void Every_catalogued_control_has_all_palettes_at_its_declared_size()
    {
        List<string> missing = [];

        foreach (KeyValuePair<string, RibbonGlyphCatalog.Entry> pair in RibbonGlyphCatalog.Controls)
        {
            foreach (RibbonGlyphPalette palette in _palettes)
            {
                if (RibbonGlyphAssets.ReadPng(pair.Value.Glyph, palette, pair.Value.Size) is null)
                {
                    missing.Add($"{pair.Key} -> {pair.Value.Glyph} {palette} {pair.Value.Size}");
                }
            }
        }

        Assert.Empty(missing);
    }

    [Fact]
    public void The_theme_split_primary_serves_a_32px_glyph()
    {
        // R5.27 icon refinement increment 1 (owner ruling D7, 2026-12-08): the theme split
        // is large, so its primary must ask the catalogue for a 32 px asset. A 16 px entry
        // in a large slot is upscaled by Excel and reads soft - the defect the owner
        // reported. The geometry is deliberately unchanged; only the size moves.
        XDocument doc = XDocument.Parse(new GanttRibbon().GetCustomUI(_workbookRibbonId));
        XElement split = doc.Descendants(_customUiNamespace + "splitButton")
            .Single(element => (string?)element.Attribute("id") == RibbonControlIds.ThemeSettingsSplit);
        Assert.Equal("large", (string?)split.Attribute("size"));

        Assert.True(
            RibbonGlyphCatalog.TryGet(RibbonControlIds.ThemeSettings, out RibbonGlyphCatalog.Entry entry));
        Assert.Equal("theme-settings", entry.Glyph);
        Assert.Equal(32, entry.Size);

        foreach (RibbonGlyphPalette palette in _palettes)
        {
            Assert.NotNull(RibbonGlyphAssets.ReadPng("theme-settings", palette, 32));
        }
    }

    [Fact]
    public void Every_large_button_with_a_catalogue_entry_serves_a_32px_glyph()
    {
        // R5.27 icon refinement increment 2: a large button must not carry a 16 px face,
        // because Excel stretches it into the large slot. The positive control proves the
        // helper reports a violation rather than passing every control.
        XDocument doc = XDocument.Parse(new GanttRibbon().GetCustomUI(_workbookRibbonId));

        Assert.Empty(LargeGlyphViolations(
            doc,
            id => RibbonGlyphCatalog.TryGet(id, out RibbonGlyphCatalog.Entry entry) ? entry.Size : null));

        Assert.Contains(RibbonControlIds.DuplicateChart, LargeGlyphViolations(doc, _ => 16));
    }

    private static List<string> LargeGlyphViolations(
        XDocument doc,
        Func<string?, int?> sizeOf)
    {
        List<string> violations = [];
        foreach (XElement button in doc.Descendants(_customUiNamespace + "button")
            .Where(element => (string?)element.Attribute("size") == "large"
                && (string?)element.Attribute("getImage") == "GetGlyph"))
        {
            string? id = (string?)button.Attribute("id");
            if (sizeOf(id) != 32)
            {
                violations.Add(id ?? "<unnamed>");
            }
        }

        return violations;
    }

    [Theory]
    [InlineData(RibbonGlyphCatalog.ColumnVisible)]
    [InlineData(RibbonGlyphCatalog.ColumnHidden)]
    [InlineData(RibbonGlyphCatalog.CellLockClosed)]
    [InlineData(RibbonGlyphCatalog.CellLockOpen)]
    [InlineData(RibbonGlyphCatalog.ChartLockClosed)]
    [InlineData(RibbonGlyphCatalog.ChartLockOpen)]
    public void Every_state_glyph_has_all_palettes_at_sixteen_pixels(string slug)
    {
        foreach (RibbonGlyphPalette palette in _palettes)
        {
            Assert.NotNull(RibbonGlyphAssets.ReadPng(slug, palette, 16));
        }
    }

    [Fact]
    public void A_catalogued_control_resolves_to_a_picture()
    {
        Assert.NotNull(RibbonGlyphAssets.ForControl("btnRefreshSheet"));
        Assert.NotNull(RibbonGlyphAssets.ForControl("btnWarnings"));
        Assert.NotNull(RibbonGlyphAssets.ForControl("btnColumnVisibilityAll"));
    }

    [Fact]
    public void An_unmapped_control_has_no_picture() =>
        Assert.Null(RibbonGlyphAssets.ForControl("btnDoesNotExist"));

    [Fact]
    public void A_null_control_has_no_picture() =>
        Assert.Null(RibbonGlyphAssets.ForControl(null));

    [Fact]
    public void The_callback_passes_the_control_id_to_the_resolver()
    {
        GlyphStubControl control = new("btnRefreshSheet");
        string? observed = null;

        object? picture = GanttRibbon.GetGlyph(
            control,
            id =>
            {
                observed = id;
                return null;
            });

        Assert.Null(picture);
        Assert.Equal("btnRefreshSheet", observed);
    }

    [Fact]
    public void The_callback_tolerates_a_null_control()
    {
        string? observed = "not-called";

        object? picture = GanttRibbon.GetGlyph(
            null,
            id =>
            {
                observed = id;
                return null;
            });

        Assert.Null(picture);
        Assert.Null(observed);
    }

    [Fact]
    public void The_ribbon_and_the_catalogue_agree_on_every_control()
    {
        // The drift gate, in process as well as in scripts/check-ribbon-glyphs.ps1: a
        // control that declares getImage without a catalogue entry renders blank, and a
        // catalogue entry the ribbon never uses is a stale asset.
        XDocument doc = XDocument.Parse(new GanttRibbon().GetCustomUI(_workbookRibbonId));

        string[] declared =
        [
            .. doc.Descendants()
                .Where(element => (string?)element.Attribute("getImage") == "GetGlyph")
                .Select(element => (string?)element.Attribute("id"))
                .Where(id => id is not null)
                .Select(id => id!),
        ];

        Assert.Equal(
            declared.OrderBy(id => id, StringComparer.Ordinal),
            RibbonGlyphCatalog.Controls.Keys.OrderBy(id => id, StringComparer.Ordinal));
    }

    [Fact]
    public void The_ribbon_declares_no_gallery_ids()
    {
        XDocument doc = XDocument.Parse(new GanttRibbon().GetCustomUI(_workbookRibbonId));

        Assert.DoesNotContain(
            doc.Descendants(),
            element => element.Attribute("imageMso") is not null);
    }

    [Fact]
    public void The_show_columns_primary_carries_a_glyph_and_the_menu_does_not()
    {
        // R5.22 moved the large control to a splitButton: the PRIMARY is the ribbon control
        // and therefore the one that carries a glyph. The menu is its drop-down; its rows
        // carry the state pictures instead.
        XDocument doc = XDocument.Parse(new GanttRibbon().GetCustomUI(_workbookRibbonId));

        XElement primary = doc.Descendants(_customUiNamespace + "button")
            .Single(element => (string?)element.Attribute("id") == "btnColumnVisibilityAll");
        XElement menu = doc.Descendants(_customUiNamespace + "menu")
            .Single(element => (string?)element.Attribute("id") == "mnuColumnVisibility");

        Assert.Equal("GetGlyph", (string?)primary.Attribute("getImage"));
        Assert.Null(menu.Attribute("getImage"));
    }

    [Fact]
    public void The_size_and_margin_primaries_carry_a_glyph_and_every_menu_row_carries_no_picture()
    {
        // R5.27 increment 3: the split PRIMARIES are the ribbon controls, so they carry
        // the glyph; the preset rows are menu children and carry no picture, because a
        // picture there only crowds the list. Replaces `The_size_dropdown_carries_no_glyph`,
        // which pinned the now-retired drop-down, and then its gallery form.
        // R5.27 icon refinement increment 3: the Size primary follows the stored preset
        // through its own callback; the Margin primary keeps the static catalogue glyph.
        XDocument doc = XDocument.Parse(new GanttRibbon().GetCustomUI(_workbookRibbonId));

        XElement sizePrimary = doc.Descendants(_customUiNamespace + "button")
            .Single(element => (string?)element.Attribute("id") == RibbonControlIds.SizeSetup);
        Assert.Equal("GetSizeImage", (string?)sizePrimary.Attribute("getImage"));
        Assert.Null(sizePrimary.Attribute("imageMso"));

        XElement marginPrimary = doc.Descendants(_customUiNamespace + "button")
            .Single(element => (string?)element.Attribute("id") == RibbonControlIds.MarginSetup);
        Assert.Equal("GetGlyph", (string?)marginPrimary.Attribute("getImage"));
        Assert.Null(marginPrimary.Attribute("imageMso"));

        foreach (string menuId in new[] { "mnuSize", "mnuMargin" })
        {
            XElement menu = doc.Descendants(_customUiNamespace + "menu")
                .Single(element => (string?)element.Attribute("id") == menuId);
            Assert.Null(menu.Attribute("getImage"));
            Assert.Null(menu.Attribute("imageMso"));

            Assert.All(
                menu.Elements(_customUiNamespace + "button"),
                row =>
                {
                    Assert.Null(row.Attribute("getImage"));
                    Assert.Null(row.Attribute("imageMso"));
                });
        }
    }

    [Fact]
    public void GetSizeImage_maps_each_preset_to_its_orientation_glyph()
    {
        // R5.27 icon refinement increment 3 (owner ruling D6, 2026-12-08): each of the four
        // fixed presets has its own picture - an upright page, a sideways page, a 16:9 slide
        // and a 4:3 slide - and Custom reuses `scaling`. Null and unknown presets fall back
        // to the caption's own default, A4 portrait.
        Assert.Equal("page-portrait", GanttRibbon.SizeGlyphSlug(SizePresets.A4Portrait));
        Assert.Equal("page-landscape", GanttRibbon.SizeGlyphSlug(SizePresets.A4Landscape));
        Assert.Equal("slide-16x9", GanttRibbon.SizeGlyphSlug(SizePresets.Presentation16x9));
        Assert.Equal("slide-4x3", GanttRibbon.SizeGlyphSlug(SizePresets.Presentation4x3));
        Assert.Equal(
            "scaling",
            GanttRibbon.SizeGlyphSlug(SizePresets.Custom(CustomSizeCm.FromClampedWidth(21.0))));
        Assert.Equal("page-portrait", GanttRibbon.SizeGlyphSlug(null));

        // The resolver seam (review finding N1): the callback hands the slug to the
        // resolver, so a test can observe the mapping without decoding a picture.
        RibbonStateService state = new();
        state.SetPreset(SizePresets.A4Landscape);
        string? observed = null;
        object? picture = GanttRibbon.GetSizeImage(
            new GlyphStubControl(RibbonControlIds.SizeSetup),
            state,
            slug =>
            {
                observed = slug;
                return null;
            });

        Assert.Null(picture);
        Assert.Equal("page-landscape", observed);
    }

    [Fact]
    public void Two_different_presets_serve_two_different_images()
    {
        // The face must be re-queried, not cached: the callback reads the stored preset on
        // every call, so picking a new size repaints with a different picture. The resolver
        // observes two slugs, and the real resolver proves both assets decode at 32 px.
        RibbonStateService state = new();
        List<string> slugs = [];
        Func<string, object?> observe = slug =>
        {
            slugs.Add(slug);
            return null;
        };

        state.SetPreset(SizePresets.A4Portrait);
        GanttRibbon.GetSizeImage(new GlyphStubControl(RibbonControlIds.SizeSetup), state, observe);

        state.SetPreset(SizePresets.Presentation16x9);
        GanttRibbon.GetSizeImage(new GlyphStubControl(RibbonControlIds.SizeSetup), state, observe);

        Assert.Equal(["page-portrait", "slide-16x9"], slugs);
        Assert.NotEqual(slugs[0], slugs[1]);
        Assert.NotNull(RibbonGlyphAssets.ForState(slugs[0], 32));
        Assert.NotNull(RibbonGlyphAssets.ForState(slugs[1], 32));
    }

    [Fact]
    public void Every_size_menu_preset_resolves_to_its_32px_pair()
    {
        // Review finding P2-1: the preset-to-asset rule used to live in four places with no
        // equality test, so a renamed slug could ship a blank Size face while every gate
        // stayed green. Walk the ACTUAL menu rows, map each id the way OnPresetRowPick
        // does, resolve the slug through the production callback, and require all
        // palettes on disk at 32 px. A renamed XML row, a renamed preset mapping or a
        // renamed slug all fail here.
        XDocument doc = XDocument.Parse(new GanttRibbon().GetCustomUI(_workbookRibbonId));
        XElement menu = doc.Descendants(_customUiNamespace + "menu")
            .Single(element => (string?)element.Attribute("id") == RibbonControlIds.SizeMenu);

        List<string> rowIds =
        [
            .. menu.Elements(_customUiNamespace + "button")
                .Select(element => (string?)element.Attribute("id"))
                .Where(id => id is not null)
                .Select(id => id!),
        ];

        Assert.Equal([.. RibbonControlIds.SizePresetRowIds, RibbonControlIds.SizeCustomItem], rowIds);
        Assert.NotEmpty(rowIds);

        foreach (string rowId in rowIds)
        {
            SizePreset? preset = string.Equals(rowId, RibbonControlIds.SizeCustomItem, StringComparison.Ordinal)
                ? SizePresets.Custom(CustomSizeCm.FromClampedWidth(21.0))
                : SizePresets.ByKey(rowId);
            Assert.NotNull(preset);

            string slug = GanttRibbon.SizeGlyphSlug(preset);
            foreach (RibbonGlyphPalette palette in _palettes)
            {
                Assert.NotNull(RibbonGlyphAssets.ReadPng(slug, palette, 32));
            }
        }
    }

    [Fact]
    public void Every_large_split_primary_serves_a_32px_glyph()
    {
        // The defect class behind increments 1 and 2: a large split primary that resolves a
        // 16 px catalogue entry is upscaled by Excel. The add-entity primaries use their own
        // callback and are pinned by their own facts.
        XDocument doc = XDocument.Parse(new GanttRibbon().GetCustomUI(_workbookRibbonId));

        Assert.Empty(LargeSplitPrimaryViolations(
            doc,
            id => RibbonGlyphCatalog.TryGet(id, out RibbonGlyphCatalog.Entry entry) ? entry.Size : 32));

        // Positive control: the helper must name the offending id, not pass every split.
        // The Margin primary is a GetGlyph split primary, so the fake 16 px answer reaches
        // the helper; the Size primary is callback-driven and is not in this set.
        Assert.Equal(
            [RibbonControlIds.MarginSetup],
            LargeSplitPrimaryViolations(
                doc,
                id => id == RibbonControlIds.MarginSetup ? 16 : 32));
    }

    private static List<string> LargeSplitPrimaryViolations(
        XDocument doc,
        Func<string?, int?> sizeOf)
    {
        List<string> violations = [];
        foreach (XElement split in doc.Descendants(_customUiNamespace + "splitButton")
            .Where(element => (string?)element.Attribute("size") == "large"))
        {
            foreach (XElement primary in split.Elements(_customUiNamespace + "button")
                .Where(button => (string?)button.Attribute("getImage") == "GetGlyph"))
            {
                string? id = (string?)primary.Attribute("id");
                if (sizeOf(id) != 32)
                {
                    violations.Add(id ?? "<unnamed>");
                }
            }
        }

        return violations;
    }

    [Fact]
    public void The_add_primaries_follow_their_label_with_their_glyph()
    {
        // R5.18g made the three primaries follow the last menu pick in their LABEL. A
        // static glyph beside a changing label is the original defect one channel over, so
        // the glyph is served by a callback that reads the same remembered choice.
        XDocument doc = XDocument.Parse(new GanttRibbon().GetCustomUI(_workbookRibbonId));

        foreach (string id in new[] { "btnAddActivity", "btnAddMilestone", "btnAddDelineator" })
        {
            XElement button = doc.Descendants(_customUiNamespace + "button")
                .Single(element => (string?)element.Attribute("id") == id);

            Assert.Equal("GetAddEntityPrimaryImage", (string?)button.Attribute("getImage"));
            Assert.Equal("GetAddEntityPrimaryLabel", (string?)button.Attribute("getLabel"));
        }
    }

    [Fact]
    public void The_element_primary_glyph_names_the_element_its_label_names()
    {
        RibbonStateService state = new();

        (GanttEntityType Type, string Slug)[] expected =
        [
            (GanttEntityType.Delineator, "delineator"),
            (GanttEntityType.Spacer, "spacer"),
            (GanttEntityType.Splitter, "splitter"),
        ];

        foreach ((GanttEntityType type, string slug) in expected)
        {
            state.RememberAddedType(type);

            Assert.Equal(
                slug,
                RibbonStateService.AddEntityPrimaryGlyph(
                    state.PrimaryTypeFor(RibbonStateService.AddEntityFamily.Element)));

            Assert.Equal(
                EntityTypeCatalog.Format(type),
                RibbonStateService.AddEntityPrimaryLabel("btnAddDelineator", state));

            Assert.NotNull(RibbonStateService.AddEntityPrimaryImage("btnAddDelineator", state));
        }
    }

    [Fact]
    public void Every_entity_type_maps_into_the_ten_primary_glyphs()
    {
        // The checker verifies these eight assets at 32 px directly, because they are
        // reached through the primary callback rather than through the catalogue. This
        // test is what keeps that list honest. The three concept slugs landed with the
        // 2026-11-17 surface revision, when the menus started drawing those rows
        // differently.
        string[] slugs =
        [
            .. Enum.GetValues<GanttEntityType>()
                .Select(RibbonStateService.AddEntityPrimaryGlyph)
                .Distinct(StringComparer.Ordinal)
                .OrderBy(slug => slug, StringComparer.Ordinal),
        ];

        Assert.Equal(
            [
                "add-activity",
                "add-milestone",
                "circle-dashed",
                "critical-milestone",
                "critical-span",
                "delineator",
                "procurement",
                "spacer",
                "span-delay",
                "splitter",
            ],
            slugs);
    }

    [Fact]
    public void Variants_that_differ_only_by_timing_keep_one_family_glyph()
    {
        // Planned, actual and baseline differ by timing, not by shape, so they keep the
        // family picture. A row whose MENU glyph changed must change here too: picking
        // Delay Event or a procurement period leaves the label naming that type, and a
        // family picture beside it is the label/glyph mismatch R5.19 removed.
        Assert.Equal("add-activity", RibbonStateService.AddEntityPrimaryGlyph(GanttEntityType.AsBuiltActivity));
        // The critical pair is the exception the owner asked for: it keeps the family
        // shape and gains the shared slash, so "critical" is visible at a glance and the
        // bar-versus-flag question stays answered.
        Assert.Equal("critical-span", RibbonStateService.AddEntityPrimaryGlyph(GanttEntityType.CriticalInterval));
        Assert.Equal("critical-milestone", RibbonStateService.AddEntityPrimaryGlyph(GanttEntityType.CriticalMilestone));

        Assert.Equal("span-delay", RibbonStateService.AddEntityPrimaryGlyph(GanttEntityType.DelayEvent));
        Assert.Equal("procurement", RibbonStateService.AddEntityPrimaryGlyph(GanttEntityType.AsBuiltProcurement));

        // The style-defined pair uses the draft ring, not a pen: the owner's live
        // review found the pen's nib reading as a padlock at 16 px, and a padlock on
        // this tab states that the cells or chart are locked.
        Assert.Equal("circle-dashed", RibbonStateService.AddEntityPrimaryGlyph(GanttEntityType.CustomActivity));
        Assert.Equal("circle-dashed", RibbonStateService.AddEntityPrimaryGlyph(GanttEntityType.CustomMilestone));
    }

    // Ported from ColumnVisibilityImagesTests: the column menu offers the five authoring
    // columns, never an engine column, so an id outside that set must not resolve to a
    // picture.
    [Theory]
    [InlineData("colId")]
    [InlineData("col")]
    [InlineData("colNope")]
    [InlineData("")]
    public void An_engine_column_never_has_a_glyph(string id) =>
        Assert.Null(RibbonGlyphAssets.ForControl(id));

    [Theory]
    [InlineData("btnToggleCellLock", "GetToggleCellLockImage")]
    [InlineData("btnToggleChartLock", "GetToggleChartLockImage")]
    public void The_lock_toggles_serve_a_state_glyph_rather_than_a_gallery_id(string id, string callback)
    {
        // Ported from LockGlyphImagesTests when that wrapper was deleted in R5.19: the
        // contract it guarded — a toggle names its own image callback and carries no
        // imageMso — is still worth pinning, and it now applies to the themed provider.
        XDocument doc = XDocument.Parse(new GanttRibbon().GetCustomUI(_workbookRibbonId));

        XElement toggle = doc.Descendants(_customUiNamespace + "toggleButton")
            .Single(element => element.Attribute("id")?.Value == id);

        Assert.Equal(callback, (string?)toggle.Attribute("getImage"));
        Assert.Null(toggle.Attribute("imageMso"));
    }

    [Theory]
    [InlineData("colType")]
    [InlineData("colDescription")]
    [InlineData("colStart")]
    [InlineData("colFinish")]
    [InlineData("colDuration")]
    public void Column_rows_keep_their_dynamic_tick_and_dash(string id)
    {
        // Ported from ColumnVisibilityImagesTests when that wrapper was deleted in R5.19.
        XDocument doc = XDocument.Parse(new GanttRibbon().GetCustomUI(_workbookRibbonId));

        XElement row = doc.Descendants(_customUiNamespace + "button")
            .Single(element => element.Attribute("id")?.Value == id);

        Assert.Equal("GetColumnVisibilityImage", (string?)row.Attribute("getImage"));
        Assert.Null(row.Attribute("imageMso"));
    }

    private sealed class GlyphStubControl(string id) : IRibbonControl
    {
        public string Id => id;

        public string Tag => string.Empty;

        public object? Context => null;
    }
}
