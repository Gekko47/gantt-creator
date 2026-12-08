# Ribbon Format, Chart and Page setup — plan (R5.27 increment 3)

Status: **plan only, revision 2.** This document changes no Ribbon XML, C#, test, script or
`docs/STATUS.md`. It is the third increment of work item
[`R5.27`](../docs/work-items/R5.27-ribbon-layout-reshape.md). Increment 1 (group merges, split
demotions, nested boxes) and increment 2 (Format reflow, date-row splits) are implemented and
staged; the increment-1 live-Excel gate is still owed.

Brief being answered, verbatim:

> "no, revert the first and last date chart layout changes. the way they were before worked better.
> format: I want the theme settings to be a split buttom with custom style being a split menu below it
> if possible. the format group must then be 2 verticalgroups, first set must be a vertical set with
> chart title, description label, date label, second vertical set must be the new split button.
> chart: can size become a split menu, margin become a split menu, with custom opening a form with all
> the page settings and a section for custom margin size. custom page size can go to that same form
> with all the page layout settings. the visible width and height labels become vertically stacked and
> become live visual labels only with no editable capability, editing custom size and margin will be
> done through the custom page layout form"

Read as four deliverables: **D-A** revert the two date-row splits; **D-B** Format becomes two vertical
columns with a theme split; **D-C** Size and Margin become split buttons; **D-D** a new Page setup modal
form plus the two edit boxes becoming read-only labels.

---

## Revision 2 — response to review

The review [`RIBBON-FORMAT-CHART-PAGE-SETUP-PLAN-REVIEW.md`](RIBBON-FORMAT-CHART-PAGE-SETUP-PLAN-REVIEW.md)
returned **Request changes: 10 blocking, 7 non-blocking**. This revision resolves all ten blocking
findings. The decisive change is the **D-C row shape**: the split menus hold a **`gallery`** whose
`item` children stay the durable preset ids, not `toggleButton` rows. That keeps
`OnSizeChange`/`OnMarginChange` (3-argument), keeps `GetSize`/`GetMargin`
(`getSelectedItemIndex`), and adds only `OnPageSetupClick`. The `gallery` is verified as a legal
`CT_MenuRegular` child by the `MenuRegular` page fetched for this revision (§3 C2), and
`CT_GalleryRegular` is verified to extend `CT_DropDownRegular`, so the gallery inherits the
drop-down's `onAction`, `getSelectedItemIndex`, `getEnabled`, `keytip`, `screentip` and `supertip`
attributes (§3 C4/C8). The row shape is therefore the *cheapest documented shape*, not merely a legal
one.

**Arithmetic, stated once and carried through §10.1.** The review's `71` is the D-C-only figure the
current pin reports when `gallery` is left out of `CommandElements`. The increment-2 record already
warns that leaving it out "silently drops an id"
([`RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:348`](RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:348)),
so this plan does not ship a blind pin. The honest baselines are:

| Shape | D-C only | Full increment | Why |
|---|---|---|---|
| `gallery` in the menu (chosen) | **73** (73 − 2 edit boxes + 2 primaries; `ddnSize`/`ddnMargin` ids retained as galleries) | **74** (+1 Format row) | the 9 preset/Custom ids stay `item`s; only `edtSizeWidthCm`/`edtMarginCm` retire |
| `button` rows with a tick image | 80 | **81** | the 9 ids become command-bearing rows; 2 primaries + 1 Format row |
| `toggleButton` rows (original plan) | 80 | **81** | same ids as the tick rows; 2-argument handlers and the `getPressed` requery unknown |

The review's `71` and the brief's `78` are therefore marked **disputed with evidence** on the
arithmetic only (see the table below); the chosen shape is still the review's recommendation, because
it saves 7 command ids and 7 gate-map entries against the row shape and removes the row-handler
callback churn. The 81-vs-71 owner choice is **not** a decision any more: the plan chooses the
gallery. What remains is whether the owner accepts the one unshipped control type, or prefers the
shipped tick-button fallback at 81 ids.

| Finding | Resolution | Where it now lives |
|---|---|---|
| **B1** `gallery` option missing; "the only literal match" false | **Adopted.** D-C uses a `gallery` in each split menu. `ddnSize`/`ddnMargin` become galleries with their ids retained; the 9 preset/Custom ids stay `item`s. D3-2 gains the gallery as the recommendation and keeps the row shapes as fallbacks. | §1, §5.2, §6.1–6.2, §10.1, §15 D3-2 |
| **B2** "2-argument row handlers" forced | **Resolved by B1.** The gallery uses the existing 3-argument `OnSizeChange`/`OnMarginChange`; the 2-argument row handlers are no longer part of the chosen shape. The tick-button rows are costed as the fallback, with 1-argument handlers and `getImage` state. | §6.2, §6.3 |
| **B3** theme split's only row duplicates the primary | **Recorded as an accepted cost** under D3-1(a); D3-1 gains option (d) "no theme split yet". The row is the configuration surface the custom-style drop-down depends on; both the primary and the row open Theme settings. | §5.2, §15 D3-1 |
| **B4** form apply path omits re-measure/repaint/restore and maps `Custom` through `ByKey` | **Fixed.** `ApplyPageSetup` is specified as snapshot → validate → build the preset (`ByKey` for the four; `SizePresets.Custom(...)` for Custom) → apply all fields → one `WithMeasurement(MeasurePlot(...))` → one `TryPersistPlotLayout` → on refusal restore the snapshot and report → `Invalidate()`. The width uses `SetSizeWidthCm`'s measured workable-minimum clamp. | §7.2, §7.4, §12.2 |
| **B5** new controls have no `RibbonState` arms | **Fixed.** Every new gated id is enumerated with its predicate: `spbThemeSettings`, `btnCustomStylesEdit`, `spbSize`, `btnSizeSetup`, `spbMargin`, `btnMarginSetup`; the two galleries keep their existing ids and arms (`SizeGallery`/`MarginGallery`). The gallery items cannot carry `getEnabled`, so they are not armed. | §6.4, §10.1 |
| **B6** step 3 does not compile (two getters read deleted constants) | **Fixed.** The two dropDown ids are retained as the gallery ids, so `SizeGallery`/`MarginGallery` replace `SizeDropdown`/`Margin` with the same string values; `GetMarginEnabled`/`GetMarginCmEnabled`/`GetSizeWidthCmEnabled` are retargeted in step 3, and the edit-box getters retire only in step 5 with their controls. No step reads a deleted constant. | §11, §13 step 3/5 |
| **B7** step 3 baselines impossible; `Custom` rows have no handler | **Fixed.** The step table is recomputed (73/74/76/76/74 command ids; 83/85/89/89/87 gate map; 10/11/13/13/13 splits). The `Custom` items are gallery items served by the existing `OnSizeChange`/`OnMarginChange` in step 3; the primaries get `OnPageSetupClick` in step 3 with a temporary body, retargeted in step 4. Every step compiles and every control resolves. | §13 |
| **B8** five affected test facts unnamed, including the 2026-12-02 margin-gate guard | **Fixed.** All five are named with their replacement assertions, plus the other affected facts: `Chart_group_declares_the_time_scale_dropdown`, `The_size_dropdown_items_are_the_size_preset_catalogue_in_order`, `Ribbon_declares_getEnabled_on_each_control_exactly_once`, `Chart_commands_are_disabled_when_another_sheet_is_active`, `Margin_and_width_gates_are_disabled_when_the_active_sheet_is_not_the_gantt_sheet`. | §10.2 |
| **B9** revert leaves `docs/REPO-MAP.md` describing deleted controls | **Fixed.** Step 1 edits [`docs/REPO-MAP.md:368-379`](../docs/REPO-MAP.md:368): removes the two date splits and the four constants, and restores the pre-increment-2 Auto-arm sentence. "Nothing else moves" is deleted. The final step updates the same section for the increment-3 controls. | §4.3, §4.4, §13 |
| **B10** ordered-pin and keytip rows are set errors | **Fixed.** The ordered pin query excludes `splitButton` and `checkBox`; it has 46 entries today and 47 after the change (Format row + two primaries − two edit boxes; the two galleries are 1:1 id replacements once `gallery` joins the query). The keytip pin has **no count**; it asserts presence, uniqueness and length. The plan no longer claims a "73-entry set" or an exact keytip count. | §10.1 |
| **N1** Chart group grows by two row heights | **Recorded.** After D-A the date rows are normal; after D-C the two size rows are `large` splits. The final Chart group has three large rows (`spbSize`, `spbMargin`, `spbDurationMode`) and two normal date rows. The live gate measures the group height at 1366/1920/2560; D3-7 records the owner's acceptance. | §14 R5, §15 D3-7 |
| **N2** glyph count 34 is conditional | **Resolved.** `btnCustomStylesEdit` carries `getImage="GetGlyph"`, so the catalogue is **35** (32 + the Format row + the two primaries). The galleries and their items carry no picture. | §10.1, §10.2 |
| **N3** `RibbonGlyphAssetsTests` retarget is vacuous | **Replaced by name.** `The_size_dropdown_carries_no_glyph` is deleted; `The_size_and_margin_primaries_carry_a_glyph_and_every_menu_row_carries_no_picture` pins the new ruling. | §10.2 |
| **N4** form field set should name exclusions once | **Added.** `ExportIncludeDataPanel`, `ExportIncludeLegend`, `ShowTitle`, `LegendPosition` and `AlternateBanding` are named as deliberately excluded in §7.1. | §7.1 |
| **N5** step 1 split-count wording contradicts itself | **Fixed.** One revert removes both date splits: 12 → 10, not 12 → 11 → 10. | §4.3, §13 step 1 |
| **N6** `Enum.GetNames<GanttPlotMargin>()` yields four names | **Fixed.** The three preset names are used with `Custom` excluded; the four margin items are static and pinned. | §11 |
| **N7** `Custom` row and primary are the same command | **Recorded.** The `Custom` item is required by the owner's words; the primary is the duplicate. The row stays; the duplication is stated in §6.3 and D3-5. | §6.3, §15 D3-5 |
| **Arithmetic dispute (review §3.2 / brief's 78)** | **Disputed with evidence.** `CommandElements` is `button`, `toggleButton`, `dropDown`, `editBox`, `checkBox` ([`RibbonLayoutContractTests.cs:300-307`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:300)); `gallery` is not in it. With `gallery` excluded, the D-C-only gallery count is 71 and the full increment is 72; with the pin corrected (required by the increment-2 record), the counts are 73 and 74. The tick/toggle row shape is 80 D-C-only and 81 full, not 78, because the two `Custom` ids move from `item` to command ids. | §6.2, §10.1 |

**Owner decisions that genuinely remain:** D3-1 (custom-style projection), D3-2 (accept the gallery or
prefer the shipped tick-button fallback), D3-3 (form field set), D3-4 (retire the two edit boxes and
the AC1 narrowing), D3-5 (primary labels), D3-7 (accept the Chart group's height change). The
`81`-vs-`71` choice is removed: the gallery is the plan's chosen shape, and the row shape is only a
fallback if the owner rejects the gallery.

---

## 1. Outcome statement

| # | Deliverable | Verdict in one line |
|---|---|---|
| D-A | Revert `spbPlotStart` / `spbPlotFinish` | **Build.** A pure revert of increment 2: two splits out, four siblings back with their exact original attributes, four constants and two truth-table clauses deleted, two increment-2 facts replaced, and the repository map updated in the same commit. |
| D-B | Format: two vertical columns, theme split | **Build, as option (i).** The theme split is legal and cheap; "custom style as a split menu" is only literally possible as a `dynamicMenu` (option ii), whose `getContent` return dialect is **unverified**, so it is deferred behind a host spike. `ddnCustomStyle` stays a `dropDown` below the split. The split's menu needs one row because the schema requires a menu whenever a primary is declared; that row duplicates the primary's Theme settings command and the duplication is recorded, not hidden. |
| D-C | Size and Margin as split buttons | **Build, with a `gallery` in each menu.** The four/five preset ids and the margin ids stay `item`s, so `OnSizeChange`/`OnMarginChange` and `GetSize`/`GetMargin` survive; only `OnPageSetupClick` is added. Command ids go **73 → 74** for the full increment (**73** for D-C alone), not 81. The 81 figure is the price of the `button`/`toggleButton` row shapes. |
| D-D | Page setup form + read-only width/margin labels | **Build.** No new settings key. The form is modal, one write per OK, Cancel mutates nothing, a refused write restores the stored snapshot and reports. Two command ids (`edtSizeWidthCm`, `edtMarginCm`) and two `onChange` names retire — the AC1 narrowing the brief authorises. |

**The single most important finding for the owner:** the split shape does **not** require converting
nine `item` ids into command-bearing rows. A `gallery` inside each menu keeps the durable preset ids,
keeps the existing 3-argument handlers and `getSelectedItemIndex` getters, and adds one new command
(`OnPageSetupClick`) and three new command ids (the two primaries and the Format row). The row shape
would add twelve command ids and retire two callback names for no user-visible capability the gallery
does not already give. The gallery's price is one unshipped control type in this repository; the
fallback is the shipped tick-button rows at 81 ids.

---

## 2. Evidence ledger

### 2.1 Facts

| # | Fact | Source |
|---|---|---|
| F1 | Format is `grpLabels` (label `"Format"`) and holds `boxFormatColumn` (vertical: `btnChartTitle`, `btnThemeSettings`, `boxCustomStyle`) plus `boxFormatRows` (vertical: `boxDescriptionLabel`, `boxDateLabel`). | [`Ribbon.xml:148-178`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:148) |
| F2 | `boxCustomStyle` is horizontal and holds `lblCustomStyle` and the dynamic `ddnCustomStyle` (`getItemCount`/`getItemID`/`getItemLabel`/`getSelectedItemIndex`/`onAction="OnCustomStyleChange"`). | [`Ribbon.xml:159-162`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:159) |
| F3 | The current date rows are `labelControl`, `editBox`, `splitButton` (primary = the picker `button` with `showLabel="false"`, menu = one `checkBox` `Auto`), inside `boxPlotStart` / `boxPlotFinish`. | [`Ribbon.xml:196-225`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:196) |
| F4 | Chart size column: `boxChartSize` (vertical) → `boxSizePreset` (`lblSize` + `ddnSize` with 5 items), `boxMargin` (`lblMargin` + `ddnMargin` with 4 items + `edtMarginCm` + `lblMarginUnit`), `boxPlotDimensions` (`lblSizeWidth` + `edtSizeWidthCm` + `lblSizeWidthUnit` + `lblPlotHeight`). | [`Ribbon.xml:241-278`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:241) |
| F5 | The two date splits are gated by their own truth-table arm, `PlotStartAuto or PlotStartDateSplit` / `PlotFinishAuto or PlotFinishDateSplit`, both on `HasActiveWorkbook && SheetInitialised && ActiveSheetIsGanttSheet`. Deleting the two `or` clauses restores the pre-increment-2 arms exactly. | [`RibbonState.cs:375-383`](../src/GanttCreator.AddIn/RibbonState.cs:375) |
| F6 | The pickers, the date boxes and the `Auto` boxes already carry the pre-increment-2 arms (`PlotStartAuto`/`PlotFinishAuto` shared; boxes and pickers shared + `!auto`). The revert therefore deletes only the two container clauses. | [`RibbonState.cs:378-394`](../src/GanttCreator.AddIn/RibbonState.cs:378) |
| F7 | `OnSizeChange` and `OnMarginChange` are three-argument handlers; `OnSizeChange` reads the selected id and treats `SizeCustom` as `SetCustomSizeMode()`; `OnMarginChange` parses the margin id and treats `Custom` as `SetMargin(Custom)`. | [`GanttRibbon.Callbacks.cs:1589-1593`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1589), [`:1146-1166`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1146), [`:1653-1675`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1653) |
| F8 | `GetSize`/`GetMargin` are the drop-down `getSelectedItemIndex` getters; `GetSizeWidthCmEnabled`/`GetMarginCmEnabled` gate the two boxes; `OnSizeWidthCmChange`/`OnMarginCmChange` are the two `onChange` handlers and both clamp rather than refuse. | [`GanttRibbon.Callbacks.cs:1618-1626`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1618), [`:1413-1423`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1413), [`:1635-1643`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1635), [`:1465-1473`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1465) |
| F9 | `GetPlotHeightLabel` formats through one helper, `FormatDimension(prefix, value, unit)`, and `GetPageWidthCm` already exists; a width readout is a two-line addition, not a new resolver. | [`GanttRibbon.Callbacks.cs:1485-1524`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1485) |
| F10 | The service exposes the single-field setters `SetMargin`/`SetMarginCm`/`SetPreset`/`SetCustomSizeMode`/`SetSizeWidthCm`, and one layout write path, `TryPersistPlotLayout()`, which writes the seven layout keys through `TryWriteSettings` (which routes to per-chart overrides when a non-default chart is active). | [`RibbonStateService.cs:1364-1514`](../src/GanttCreator.AddIn/RibbonStateService.cs:1364); [`RibbonStateService.State.cs:291-307`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:291), [`:318`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:318), [`:412-424`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:412) |
| F11 | The settings keys that exist today and cover every page-layout field are `SizePreset`, `SizeWidthCm`, `SizeHeightCm`, `Margin`, `MarginCm`. `SizeHeightCm` is a measurement cache and "is never an input". | [`GanttCatalogues.cs:396-408`](../src/GanttCreator.Core/GanttCatalogues.cs:396), [`:485-487`](../src/GanttCreator.Core/GanttCatalogues.cs:485); [`RibbonState.cs:166-172`](../src/GanttCreator.AddIn/RibbonState.cs:166) |
| F12 | Margin validation band already exists: `DefaultCustomCm = 1.78`, `MinimumCustomCm = 0.0`, `MaximumCustomCm = 10.0`; `PresetCm` names Narrow 0.635 / Normal 1.78 / Wide 2.54 and throws for `Custom`. `GanttPlotMargin` has four members, `Custom` included. | [`PlotMargins.cs:21-34`](../src/GanttCreator.Core/PlotMargins.cs:21), [`:46-72`](../src/GanttCreator.Core/PlotMargins.cs:46) |
| F13 | `SizePreset` already carries a user-facing `DisplayName` (`"A4 (portrait)"`, `"Presentation 16:9"`, `"Custom"`), so a projecting caption needs no second label table. | [`SizePreset.cs:36-47`](../src/GanttCreator.Core/SizePreset.cs:36), [`:65-94`](../src/GanttCreator.Core/SizePreset.cs:65), [`:122-127`](../src/GanttCreator.Core/SizePreset.cs:122) |
| F14 | The modal-form idiom to copy: `ThemeSettingsForm(ThemeEditRequest, Func<ThemeEditRequest,bool>? write)`; the dialog validates before closing, performs its own write when one is injected, exposes `GetValidatedRequest()`, has a test-only `SetValidatedRequestForTesting`, exposes `WroteRequest`, and the service exposes `protected virtual DialogResult ShowThemeSettingsDialog(ThemeSettingsForm)`. A refused write is reported as `"Failed to write theme settings: {Refusal}"` and the dialog closes. | [`ThemeSettingsForm.cs:197`](../src/GanttCreator.AddIn/ThemeSettingsForm.cs:197), [`:479`](../src/GanttCreator.AddIn/ThemeSettingsForm.cs:479), [`:557`](../src/GanttCreator.AddIn/ThemeSettingsForm.cs:557), [`:568`](../src/GanttCreator.AddIn/ThemeSettingsForm.cs:568), [`:575`](../src/GanttCreator.AddIn/ThemeSettingsForm.cs:575); [`RibbonStateService.State.cs:431-526`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:431) |
| F15 | The plot-layout write refusal sentence in use is `"The plot settings could not be saved."`; validation failures are shown in the dialog and keep it open. | [`RibbonStateService.State.cs:320`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:320), [`:346`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:346), [`:361-362`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:361); [`ThemeSettingsForm.Handlers.cs:1567`](../src/GanttCreator.AddIn/ThemeSettingsForm.Handlers.cs:1567) |
| F16 | Contract baselines today: **73** command ids, **46** `onAction` names, **4** `onChange` names, an **85**-entry gate map (73 commands + 12 splits), **12** splits. | [`RibbonLayoutContractTests.cs:32-114`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:32), [`:117-165`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:117), [`:173-179`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:173), [`:186-281`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:186), [`:487`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:487) |
| F17 | A second ordered pin lists every `getEnabled`-bearing `button`/`toggleButton`/`dropDown`/`menu`/`editBox` in document order, grouped by element type; it has **46** entries and excludes `splitButton` and `checkBox`. | [`GanttRibbonXmlTests.cs:386-543`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:386) |
| F18 | Every actionable control must carry a unique 1–3 character keytip plus screentip and supertip; the keytip pin asserts presence, uniqueness and length only — it has **no count**. | [`GanttRibbonXmlTests.Callbacks.cs:352-385`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.Callbacks.cs:352) |
| F19 | Every control declaring `getImage="GetGlyph"` must appear in the generated glyph catalogue, and every catalogue entry must be used; the catalogue is keyed by control id. `ddnSize`, `ddnMargin`, `edtSizeWidthCm` and `edtMarginCm` are **not** in it today, so retiring them costs no glyph entry. | [`RibbonGlyphCatalog.g.cs:99-111`](../src/GanttCreator.AddIn/RibbonGlyphCatalog.g.cs:99); [`check-ribbon-glyphs.ps1:240-288`](../scripts/check-ribbon-glyphs.ps1:240); [`gen-ribbon-glyphs.ps1:322-370`](../scripts/gen-ribbon-glyphs.ps1:322) |
| F20 | `RibbonGlyphAssetsTests` reads `ddnSize` to assert that a menu-style control carries no picture, and `RibbonValueContractTests`/`GanttRibbonXmlTests` assert the retired getters are non-null and never throw — both facts must move with the controls. | [`RibbonGlyphAssetsTests.cs:186-203`](../tests/GanttCreator.AddIn.Tests/RibbonGlyphAssetsTests.cs:186); [`RibbonValueContractTests.cs:52-56`](../tests/GanttCreator.AddIn.Tests/RibbonValueContractTests.cs:52); [`GanttRibbonXmlTests.cs:623-624`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:623) |
| F21 | The `ddnCustomStyle` gate is unchanged and stays valid for a `dropDown` below the split: shared + one style-key row + at least one custom key. | [`RibbonState.cs:357-360`](../src/GanttCreator.AddIn/RibbonState.cs:357) |
| F22 | The Columns menu is the shipped per-item selection idiom: `button` rows with `getLabel="GetColumnVisibilityLabel"`, `getImage="GetColumnVisibilityImage"` and the 1-argument `onAction="OnColumnVisibilityToggle"`. | [`Ribbon.xml:109-114`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:109); [`GanttRibbon.Callbacks.cs:824-879`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:824); [`RibbonStateService.State.cs:1476-1499`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:1476) |
| F23 | `CommandElements` is exactly `button`, `toggleButton`, `dropDown`, `editBox`, `checkBox`; `gallery` is not in it. The 73-id baseline is the count of those elements. | [`RibbonLayoutContractTests.cs:300-307`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:300), [`:317`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:317) |
| F24 | The increment-2 record already costed a `gallery` as the only shape change that needs **no new callback**: the five ids stay `item` ids, `OnSizeChange`/`GetSize` work unchanged because a gallery `onAction` has the drop-down's three-argument shape. | [`RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:232-238`](RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:232) |
| F25 | `SizePresets.ByKey` is fixed-only and returns `null` for `Custom`; the custom preset is constructed with `SizePresets.Custom(CustomSizeCm.FromClampedWidth(widthCm))`. | [`SizePreset.cs:108-128`](../src/GanttCreator.Core/SizePreset.cs:108), [`:159-160`](../src/GanttCreator.Core/SizePreset.cs:159); [`RibbonStateService.cs:1464`](../src/GanttCreator.AddIn/RibbonStateService.cs:1464), [`:1500`](../src/GanttCreator.AddIn/RibbonStateService.cs:1500) |
| F26 | `SetSizeWidthCm` clamps to `max(CustomSizeCm.ClampWidth(widthCm), max(CustomSizeCm.MinimumCm, workableMinimumFromMeasurement))`; the workable minimum comes from `MeasurePlot(_hiddenColumns)` and `measurement.WorkableMinimumWidthPt`. | [`RibbonStateService.cs:1490-1500`](../src/GanttCreator.AddIn/RibbonStateService.cs:1490) |
| F27 | Every existing layout setter re-measures (`WithMeasurement(MeasurePlot(_hiddenColumns))`), calls `TryPersistPlotLayout()` (ignoring the result) and calls `Invalidate()`. `SetDurationMode` is the one setter that restores on refusal. | [`RibbonStateService.cs:1364-1514`](../src/GanttCreator.AddIn/RibbonStateService.cs:1364); [`RibbonStateService.cs:1193-1207`](../src/GanttCreator.AddIn/RibbonStateService.cs:1193) |
| F28 | `docs/REPO-MAP.md` names the two date splits and all four date-split constants as the current shipped surface. | [`docs/REPO-MAP.md:368-379`](../docs/REPO-MAP.md:368) |
| F29 | The five test facts the review found unnamed are live and named in §10.2: the Chart drop-down set, the Size item order, the getEnabled-exactly-once list, the no-chart chart-command fact, and the 2026-12-02 margin/width gate guard. | [`GanttRibbonChartTests.cs:126-128`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:126), [`:661-674`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:661); [`GanttRibbonXmlTests.Callbacks.cs:151-196`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.Callbacks.cs:151); [`RibbonStateSnapshotTests.cs:390-392`](../tests/GanttCreator.AddIn.Tests/RibbonStateSnapshotTests.cs:390); [`RibbonStateGateTests.cs:207-223`](../tests/GanttCreator.AddIn.Tests/RibbonStateGateTests.cs:207) |
| F30 | The 2007 Fluent UI Part 3 table gives the gallery's callback arities: `onAction` is `(control, selectedId, selectedIndex)` and `getSelectedItemIndex` is `(control)`. | [2007 Part 3, Table 4](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2007/aa722523%28v=office.12%29) |

### 2.2 Inferences (stated as such)

| # | Inference | Why it matters |
|---|---|---|
| I1 | A `splitButton` with a primary but no `menu` is schema-invalid: `CT_SplitButtonRegular` is one `sequence minOccurs="0"` containing an optional `button`/`toggleButton` choice and then a mandatory `menu`. A split with no children at all is schema-legal but fails the repository's split pin. | The theme split cannot exist "because the user asked for a split" with nothing in its menu; the menu must carry a real row. |
| I2 | A menu's children are visible only while the menu is open, so the closed-state value must be projected onto the split's caption. The gallery's selection is visible while the menu is open; the caption carries it while closed. | Any capability that today reads a value from a closed `dropDown` must be re-projected onto a control that is visible while closed. |
| I3 | A `gallery` in a menu is `CT_GalleryRegular`, which extends `CT_DropDownRegular`; it therefore inherits `onAction`, `getSelectedItemIndex`, `getEnabled`, `keytip`, `screentip` and `supertip`, and adds `columns`/`rows`/`itemWidth`/`itemHeight`/`showItemLabel`. It has no `size`; the top-level `CT_Gallery` has `size`. | The gallery can replace the dropDown 1:1 with no callback change and no `size` attribute; `columns="1"` gives a one-column list. |
| I4 | `GetSizeCaptionLabel` can project `SizePreset.DisplayName` and `GetMarginCaptionLabel` can project the enum name plus `PresetCm`, with no new catalogue, no new settings key and no duplicated label table. | Keeps the closed-state value visible at zero data cost. |
| I5 | A `dynamicMenu` inside a menu receives `CT_DynamicMenuRegular`, which has no `size`; only a top-level `dynamicMenu` can be sized. | A `dynamicMenu` placed in a split's menu is always fixed-size, which is what a menu wants. |
| I6 | The gallery's `item` children cannot carry `getEnabled`; the gallery is gated as a whole. The margin gallery must therefore be gated on `GetMarginEnabled` (shared and not Custom size), and the always-live `btnMarginSetup` primary is the escape path from the Custom-size state. | The margin gallery cannot disable only its preset items while keeping `Custom` live; the primary carries that role. |

### 2.3 Unknowns

| # | Unknown | Handling |
|---|---|---|
| U1 | The exact XML dialect `getContent` must return: element set, whether ids may repeat across requeries, whether callbacks named inside the returned markup resolve to the add-in's handlers, and whether a namespace declaration is required. Microsoft documents only that `getContent` "retrieves XML content that describes the menu". | Blocks option (ii). Needs a disposable live-host spike recorded in `docs/STATUS.md` before it is designed in. |
| U2 | Whether a `gallery` inside a split's menu renders its selection and its one-column item list in this tab's theme. | Host-only. The gallery is a documented menu child (C2) and inherits the drop-down's callbacks (I3), but it has never shipped in this repository. The live gate must open both menus and observe the selected item. |
| U3 | Whether Excel re-queries a gallery's `getSelectedItemIndex` when the menu opens. | The caption carries the closed-state value; the gallery's selection is only needed while open. The live gate observes it after a preset change. |
| U4 | The Chart group's height after the two size rows become `large` splits and the date rows return to normal height. | Host measurement at 1366/1920/2560; recorded, not asserted. D3-7 records the owner's acceptance. |

No tool output is claimed beyond the reads, searches and Microsoft pages cited. **No build, test or
gate was run for this plan.**

---

## 3. Microsoft constraints, verified and cited

All pages retrieved 2026-12-08. The `MenuRegular`, `GalleryRegular`, `SplitButtonRegular` and
`DynamicMenuRegular` pages and the 2007 Part 3 page were fetched for this revision; the
`ButtonRegular`/`ToggleButtonRegular`/`DropDownRegular`/`EditBox` pages were cited by the original
plan and are not load-bearing for the chosen gallery shape.

| # | Question | Answer | Source |
|---|---|---|---|
| C1 | Split button child order | `CT_SplitButtonRegular` children are `button` (`CT_VisibleButton`) **or** `toggleButton` (`CT_VisibleToggleButton`), then `menu` (`CT_MenuRegular`). The XSD is one `sequence minOccurs="0"` containing `choice minOccurs="0"` and then a mandatory `menu`. So: primary first, menu second; a primary without a menu is invalid. | [SplitButtonRegular](https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.splitbuttonregular?view=openxml-3.0.1) |
| C2 | Menu child list | `control`, `button`, `checkBox`, `gallery`, `toggleButton`, `menuSeparator`, `splitButton`, `menu`, `dynamicMenu`. **No** `dropDown`, `editBox` or `comboBox`. The `MenuRegular` page lists `gallery` as a `CT_GalleryRegular` child. | [MenuRegular](https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.menuregular?view=openxml-3.0.1); [MenuRoot](https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.menuroot?view=openxml-3.0.1) |
| C3 | Can a `menu` contain a `dynamicMenu`, and what does `getContent` return? | **Yes.** `CT_MenuRegular`'s child list includes `dynamicMenu` as `CT_DynamicMenuRegular`; `getContent` is an `ST_Delegate` attribute ("called to determine the contents of this menu control"); the callback shape is `string GetContent(IRibbonControl control)` and Microsoft describes it as "retrieves XML content that describes the menu". `invalidateContentOnDrop` (Boolean) forces a requery on each drop. The **markup dialect of the returned string is not specified** — U1. | [DynamicMenuRegular](https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.dynamicmenuregular?view=openxml-3.0.1); [2007 Part 3, Tables 4 and 5](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2007/aa722523%28v=office.12%29) |
| C4 | `size` legality | `CT_SplitButton` extends `CT_SplitButtonRegular` with `AG_SizeAttributes` → `size`/`getSize` legal **on the container only**. `CT_DynamicMenu` extends `CT_DynamicMenuRegular` with `AG_SizeAttributes`; the regular form (in a menu) has none. `CT_MenuRegular` has `itemSize` (`ST_ItemSize`), not `size`. `CT_DropDownRegular` has `AG_Action`/`AG_Enabled`/`AG_Image`/`AG_DropDownAttributes` + `getSelectedItemID`/`getSelectedItemIndex`/`showItemLabel` and **no** `AG_SizeAttributes`. `CT_GalleryRegular` extends `CT_DropDownRegular` and adds `columns`/`rows`/`itemWidth`/`itemHeight`/`showItemLabel`; it has **no** `size`. `CT_EditBox` has `AG_Enabled`, `AG_Image`, `maxLength`, `getText`, `onChange`, `sizeString` and **no** `AG_SizeAttributes`. Microsoft states plainly: "The **getSize** and **size** attributes do not apply to menu items. Instead the size is based on the item size for menu items." | [SplitButton](https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.splitbutton?view=openxml-3.0.1); [GalleryRegular](https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.galleryregular?view=openxml-3.0.1); [DropDownRegular](https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.dropdownregular?view=openxml-3.0.1); [EditBox](https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.editbox?view=openxml-3.0.1); [2007 Part 3](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2007/aa722523%28v=office.12%29) |
| C5 | Can a `button` in a menu express selection? | **No.** `CT_ButtonRegular` is `CT_Control` + `AG_Action` + `AG_Enabled` + `AG_Description` + `AG_Image`. It has no `AG_Pressed`, so a button row cannot show a selected state by itself. | [ButtonRegular](https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.buttonregular?view=openxml-3.0.1) (cited; not re-fetched in this revision) |
| C6 | Can a `toggleButton` in a menu express selection? | **Yes, while the menu is open.** `CT_ToggleButtonRegular` is `CT_ButtonRegular` + `AG_Pressed`, i.e. `getPressed` (`bool GetPressed(IRibbonControl)`). `CT_CheckBox` also has `getPressed`. Neither is visible while the menu is closed. | [ToggleButtonRegular](https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.togglebuttonregular?view=openxml-3.0.1) (cited; not re-fetched in this revision) |
| C7 | Callback arities | `button.onAction` = `(control)`; `toggleButton.onAction` = `(control, pressed)`; `checkBox.onAction` = `(control, pressed)`; `dropDown.onAction` and **`gallery.onAction`** = `(control, selectedId, selectedIndex)`; `gallery.getSelectedItemIndex` = `(control)`. | [2007 Part 3, Table 4](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2007/aa722523%28v=office.12%29) |
| C8 | Gallery attributes | `CT_GalleryRegular` inherits `CT_DropDownRegular`'s `onAction`, `getSelectedItemIndex`, `getItemCount`, `getItemID`, `getItemLabel`, `getItemImage`, `getEnabled`, `keytip`, `screentip`, `supertip` and adds `columns`, `rows`, `itemWidth`, `itemHeight`, `showItemLabel`. The `GalleryRegular` page lists `item` and `button` as its children. | [GalleryRegular](https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.galleryregular?view=openxml-3.0.1) |

**Consequences used below.** Every primary and every menu is a `button` (C1/C5); the Size/Margin menus
hold a **`gallery`** whose items are the durable preset ids (C2/C8); the gallery's `onAction` keeps
`OnSizeChange`/`OnMarginChange` and its `getSelectedItemIndex` keeps `GetSize`/`GetMargin` (C7/C8);
the `Custom` items route to the form from inside those same 3-argument handlers; the Size/Margin
captions must project the closed-state value because no menu child can (I2). The theme split's menu
holds one `button` row because a primary must carry a menu (C1).

---

## 4. D-A — revert the two date-row splits

### 4.1 What "before" means, quoted

The pre-increment-2 shape is stated by the reviewed increment-2 design record:

> "Each date row is exactly `labelControl`, `editBox`, icon-only `button` (`showLabel="false"`),
> `checkBox` labelled `Auto`; the edit box and picker share the `!auto` gate, the check box carries the
> shared chart gate."
> — [`plans/RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:64`](RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:64)

and the increment that changed it states exactly what it did, so the revert is its inverse:

> "`spbPlotStart` / `spbPlotFinish` hold the existing `btnPlotStartCalendar` /
> `btnPlotFinishCalendar` as their large primary and the existing `chkPlotStartAuto` /
> `chkPlotFinishAuto` as their single menu row. **The picker stays direct** […]"
> — [`docs/work-items/R5.27-ribbon-layout-reshape.md:195-198`](../docs/work-items/R5.27-ribbon-layout-reshape.md:195)

### 4.2 The edit

In [`Ribbon.xml:196-225`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:196), each row becomes
four siblings in `boxPlotStart` / `boxPlotFinish`:

```xml
<box id="boxPlotStart" boxStyle="horizontal">
  <labelControl id="lblPlotStartDate" label="Start"/>
  <editBox id="edtPlotStartDate" keytip="SD" screentip="Explicit start date"
           supertip="The chart start date in dd-mmm-yy form. It is disabled while the automatic start is checked."
           getText="GetPlotStartDate" getEnabled="GetPlotStartDateEnabled"
           onChange="OnPlotStartDateChange" sizeString="dd-mmm-yy"/>
  <button id="btnPlotStartCalendar" label="Start date" showLabel="false" keytip="SC"
          getImage="GetGlyph" screentip="Pick a start date"
          supertip="… pre-increment-2 sentence, restored from the pre-increment-2 commit …"
          getEnabled="GetEnabled" onAction="OnPlotStartCalendarClick"/>
  <checkBox id="chkPlotStartAuto" label="Auto" keytip="SA" screentip="Automatic start date"
            supertip="Lets the chart start at the first activity. Uncheck to type or pick an explicit start date."
            getPressed="GetPlotStartAuto" getEnabled="GetEnabled" onAction="OnPlotStartAutoClick"/>
</box>
```

The finish row is the exact mirror (`lblPlotFinishDate`, `edtPlotFinishDate` with `FD`/`FC`/`FA`,
`btnPlotFinishCalendar`, `chkPlotFinishAuto`). Every existing attribute of the four controls is kept
verbatim; the picker's `getEnabled="GetEnabled"` and the Auto box's `getEnabled="GetEnabled"` are
unchanged, because their truth-table arms already carry the `!auto`/shared predicates (F6). The R5.1a
comment is restored, plus one line recording the 2026-12-08 revert so a later tidy-up cannot re-split
it silently. The pickers' supertips are restored from the pre-increment-2 commit, because the Auto box
is a sibling again rather than a menu row. The exact sentence is not quoted by the design record, so
the implementer restores it from the pre-increment-2 commit rather than re-authoring it; the current
split's "open this button's list" sentence is not the pre-increment-2 text.

### 4.3 Every artefact that must go

| Artefact | Location | Action |
|---|---|---|
| `spbPlotStart`, `mnuPlotStartDate`, `spbPlotFinish`, `mnuPlotFinishDate` | [`Ribbon.xml:208-224`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:208) | delete the two `splitButton` wrappers and their menus; keep the four children as siblings |
| `PlotStartDateSplit`, `PlotStartDateMenu`, `PlotFinishDateSplit`, `PlotFinishDateMenu` | [`RibbonControlIds.cs:312-334`](../src/GanttCreator.AddIn/RibbonControlIds.cs:312) | delete all four constants |
| `or RibbonControlIds.PlotStartDateSplit` / `or RibbonControlIds.PlotFinishDateSplit` | [`RibbonState.cs:378-383`](../src/GanttCreator.AddIn/RibbonState.cs:378) | delete the two `or` clauses; the surviving arms are the pre-increment-2 ones (F6) |
| `spbPlotStart|GetEnabled`, `spbPlotFinish|GetEnabled` | `ExpectedGateMap` [`RibbonLayoutContractTests.cs:279-280`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:279) | delete two entries (85 → **83**; splits 12 → **10**) |
| `The_date_rows_keep_the_picker_direct_and_put_auto_in_its_menu` | [`RibbonLayoutContractTests.cs:451-478`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:451) | **replace** with `The_date_rows_keep_the_picker_as_a_sibling_and_carry_no_split`: asserts the four siblings in order, `showLabel="false"`, the pickers' `GetEnabled`/`onAction`, the Auto boxes' `getPressed`, and that no `splitButton` exists inside `boxChartDates` (stronger: it also pins absence) |
| `The_date_splits_stay_enabled_while_auto_is_checked` | [`RibbonStateGateTests.cs:106-136`](../tests/GanttCreator.AddIn.Tests/RibbonStateGateTests.cs:106) | **replace** with `The_date_picker_is_disabled_while_auto_is_checked_and_the_auto_box_stays_live`, which asserts the surviving state facts (`PlotStartAuto`/`PlotFinishAuto` live, pickers disabled) and that no split container exists |
| Split count 12 → **10** | [`RibbonLayoutContractTests.cs:487`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:487) | updated in the same commit; one revert removes both splits |
| `docs/REPO-MAP.md` R5.27 bullets | [`docs/REPO-MAP.md:368-379`](../docs/REPO-MAP.md:368) | remove the two date splits from the RibbonX bullet; remove the four date-split constants from the AddIn bullet; replace "puts the two date splits on the Auto arm" with the pre-increment-2 description (the pickers and Auto boxes keep their pre-increment-2 arms) |

The ordered pin does not change: it queries `button`/`toggleButton`/`dropDown`/`menu`/`editBox`,
excludes `splitButton`, and the pickers and edit boxes keep their ids and `getEnabled` attributes
(F17). The keytip pin does not change: the split containers carried no keytips, and the pickers/Auto
boxes keep `SC`/`SA`/`FC`/`FA`. The glyph catalogue does not change: the pickers keep their glyphs.

### 4.4 What the revert does **not** do

It does not touch `docs/STATUS.md`, the increment-2 historical record, any command id, any callback
name, any surviving control's gate attribute, or any `RibbonState.IsVisible` predicate. It does not
reintroduce the pre-increment-2 "Auto tick visible while closed" behaviour: the Auto box is a sibling
again, so its tick is visible on the ribbon face, which is the capability the increment-2 split had
moved into the menu. The `docs/REPO-MAP.md` edit is part of step 1, not a follow-up, because the map
describes the shipped surface and would otherwise contradict the same commit.

---

## 5. D-B — Format becomes two vertical columns

### 5.1 The shape

```xml
<group id="grpLabels" label="Format" getVisible="GetVisible">
  <!-- Column 1: the chart-wide title, then the two per-row label rows. -->
  <box id="boxFormatColumn" boxStyle="vertical">
    <button id="btnChartTitle" .../>
    <box id="boxDescriptionLabel" boxStyle="horizontal">…</box>
    <box id="boxDateLabel" boxStyle="horizontal">…</box>
  </box>
  <!-- Column 2: theme settings as a split, the custom-style assignment below it. -->
  <box id="boxFormatTheme" boxStyle="vertical">
    <splitButton id="spbThemeSettings" size="large" getEnabled="GetEnabled">
      <button id="btnThemeSettings" ... unchanged …/>
      <menu id="mnuThemeSettings">
        <button id="btnCustomStylesEdit" label="Custom styles..." keytip="TC"
                getImage="GetGlyph" getEnabled="GetEnabled"
                screentip="Manage custom styles"
                supertip="Creates, renames and deletes the custom styles the row selector assigns. Opens the same Theme settings dialog as the button beside it."
                onAction="OnThemeSettingsClick"/>
      </menu>
    </splitButton>
    <box id="boxCustomStyle" boxStyle="horizontal">
      <labelControl id="lblCustomStyle" label="Custom style:"/>
      <dropDown id="ddnCustomStyle" … unchanged …/>
    </box>
  </box>
</group>
```

`boxFormatRows` is dissolved: `boxDescriptionLabel` and `boxDateLabel` become children of
`boxFormatColumn`, as the brief asks. `btnThemeSettings` keeps its id, label, gate, keytip and
callback; it only loses its direct-child status (it becomes the split's primary). `ddnCustomStyle`
and its caption do not move beyond the new column. `boxFormatTheme` is a layout container only.

### 5.2 The options, evaluated

| Option | Shape | Satisfies which of the user's words | Schema | Contract | Verdict |
|---|---|---|---|---|---|
| **i** | `ddnCustomStyle` stays a `dropDown` below the split; the split's menu holds one row, `btnCustomStylesEdit` ("Custom styles..."), which opens the Theme settings dialog | "theme settings … a split button" ✅; "custom style … below it" ✅; "custom style being a split menu" ❌ (it is still a drop-down) | split primary + one-row menu = C1; `dropDown` outside a menu ✅ | no callback change (row reuses `OnThemeSettingsClick`); +3 ids (2 containers + 1 command) | **Recommended for increment 3** |
| **ii** | The split's menu holds a `dynamicMenu` whose `getContent` returns the style-key rows, replacing `ddnCustomStyle` | all three ✅ literally | `dynamicMenu` in a menu = `CT_DynamicMenuRegular` ✅ (C3); `getContent` return dialect **unverified** (U1) | new `getContent` callback returning markup; per-row ids become command ids; row assignment needs a 1- or 2-argument callback; the "no styles" state needs a disabled explanatory row | **Deferred** — the only literal match, but not safe to build now |
| **iii** | The menu's single row opens the Theme settings dialog and `ddnCustomStyle` is removed | "a split with a menu" ✅; "custom style" ❌ — per-row assignment is gone | ✅ | retires `ddnCustomStyle` and its five callbacks | **Rejected as a replacement**; its row is exactly option (i)'s row |
| **iv** | No theme split; `btnThemeSettings` stays a direct button and `ddnCustomStyle` stays below it | "theme settings … a split button" ❌ | ✅ | 0 new ids, 0 new callbacks | **Cheapest, but does not answer the brief's explicit split request**; the fallback if the owner rejects the duplicate row |

**Why (i) and not (ii), stated plainly.** Option (ii) is the only form that literally makes the custom
style "a split menu", and it is schema-legal. It is not safe to build now: `getContent`'s returned
markup dialect is not documented (U1), no `dynamicMenu` has ever shipped in this repository, and a
malformed return fails **inside Excel at runtime**, not at build time — outside every automated gate
this project has. The repository's own rule is to verify an uncertain Office behaviour against primary
documentation before relying on it; the documentation stops at "XML content that describes the menu".
It therefore needs a disposable host spike recorded in `docs/STATUS.md` before design, and its own
work item (it retires `ddnCustomStyle` and adds a callback).

**Why the menu cannot be empty.** A split with a primary and no menu is schema-invalid (C1), and an
empty menu fails the split pin (F16). So the theme split *must* carry at least one row. The honest row
is the one that manages the styles the drop-down assigns: "Custom styles..." → the Theme settings
dialog, which is where styles are created, renamed and deleted.

**The duplicate is recorded, not hidden (B3).** The row calls the same `OnThemeSettingsClick` as the
primary, so the arrow opens a one-row menu that repeats the button beside it. That buys no new
capability; it is the price of a legal split whose only honest menu content is the configuration
surface. The owner can choose (iv) instead, which costs no ids and does not answer the split request.
The plan recommends (i) because the owner explicitly asked for the split, and records the duplication
as an accepted cost.

**Consequence to record.** Option (i) does **not** deliver "custom style as a split menu". The owner
should decide whether to accept (i) now and queue (ii) behind a host spike, keep the theme split out
entirely until (ii) is verified (iv), or accept the duplicate row (i). That is D3-1.

---

## 6. D-C — Size and Margin become split buttons

### 6.1 The shape

```xml
<box id="boxChartSize" boxStyle="vertical">
  <box id="boxSizePreset" boxStyle="horizontal">
    <labelControl id="lblSize" getLabel="GetSizeCaptionLabel"/>
    <splitButton id="spbSize" size="large" getEnabled="GetEnabled">
      <button id="btnSizeSetup" label="Size setup..." keytip="SU" getImage="GetGlyph"
              getEnabled="GetEnabled" screentip="Edit the page size"
              supertip="Opens the Page setup form on the Size section, where the preset, the custom width and the page margin are edited together."
              onAction="OnPageSetupClick"/>
      <menu id="mnuSize">
        <gallery id="ddnSize" columns="1" showItemLabel="true" keytip="SZ"
                 getEnabled="GetEnabled" getSelectedItemIndex="GetSize"
                 onAction="OnSizeChange" screentip="Output size"
                 supertip="Chooses the page or slide size the chart is generated for, or Custom to open the Page setup form. The current size is shown beside the menu.">
          <item id="A4Portrait" label="A4 (portrait)"/>
          <item id="A4Landscape" label="A4 (landscape)"/>
          <item id="Presentation16x9" label="Presentation 16:9"/>
          <item id="Presentation4x3" label="Presentation 4:3"/>
          <item id="SizeCustom" label="Custom size..."/>
        </gallery>
      </menu>
    </splitButton>
  </box>
  <box id="boxMargin" boxStyle="horizontal">
    <labelControl id="lblMargin" getLabel="GetMarginCaptionLabel"/>
    <splitButton id="spbMargin" size="large" getEnabled="GetEnabled">
      <button id="btnMarginSetup" label="Margin setup..." keytip="MU" getImage="GetGlyph"
              getEnabled="GetEnabled" screentip="Edit the page margin"
              supertip="Opens the Page setup form on the Margin section, where the margin preset and the custom margin are edited. Available while the size is Custom, which is how a custom size is left."
              onAction="OnPageSetupClick"/>
      <menu id="mnuMargin">
        <gallery id="ddnMargin" columns="1" showItemLabel="true" keytip="M"
                 getEnabled="GetMarginEnabled" getSelectedItemIndex="GetMargin"
                 onAction="OnMarginChange" screentip="Page margin"
                 supertip="Chooses the chart page margin. Custom opens the Page setup form. Disabled while the size is Custom, because a custom size ignores page margins; the Margin setup button stays available.">
          <item id="Narrow" label="Narrow (0.635 cm)"/>
          <item id="Normal" label="Normal (1.78 cm)"/>
          <item id="Wide" label="Wide (2.54 cm)"/>
          <item id="Custom" label="Custom margin..."/>
        </gallery>
      </menu>
    </splitButton>
  </box>
  <box id="boxPlotReadouts" boxStyle="vertical">
    <labelControl id="lblPlotWidth" getLabel="GetPlotWidthLabel"/>
    <labelControl id="lblPlotHeight" getLabel="GetPlotHeightLabel"/>
  </box>
</box>
```

The two galleries keep the `ddnSize`/`ddnMargin` ids (element type change only, exactly the
increment-2 C1 pattern at [`RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:243-252`](RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:243)).
The nine preset/Custom ids stay `item` ids, so they are not command ids and do not enter the
retention baseline. The two primaries are the only new command controls in the two rows. The
`Custom` items route through the existing 3-argument handlers: `OnSizeChange` sees `SizeCustom` and
`OnMarginChange` sees `Custom`, and both open the form (step 4) instead of switching mode immediately.

**The two primaries are distinguished in one sentence.** `btnSizeSetup` opens the Page setup form on
the **Size** section; `btnMarginSetup` opens the same form on the **Margin** section, so the labels and
the focused section distinguish them even though both reach the same dialog.

### 6.2 The three candidate menu shapes, costed

| | `gallery` in the menu (chosen) | `button` rows with a tick image (fallback) | `toggleButton` rows (original plan) |
|---|---|---|---|
| Preset ids | stay `item` ids | become 9 command ids | become 9 command ids |
| D-C command ids | **73** (73 − 2 edit boxes + 2 primaries) | **80** (73 − 4 + 11) | **80** (73 − 4 + 11) |
| Full command ids | **74** (+1 Format row) | **81** | **81** |
| New `onAction` names | +1 (`OnPageSetupClick`); `OnSizeChange`/`OnMarginChange` survive | +3 (`OnSizeRowClick`, `OnMarginRowClick`, `OnPageSetupClick`); the two 3-argument names retire | +3, same as the tick rows |
| New row getters | 0 (`GetSize`/`GetMargin` survive) | 2 (`GetSizeRowImage`/`GetMarginRowImage`, 1-argument) | 2 (`GetSizeRowPressed`/`GetMarginRowPressed`, 1-argument) |
| Closed-state value | caption getter (same for all three) | caption getter | caption getter |
| Schema | `gallery` is a proven `MenuRegular` child (C2); the control type is unshipped here (U2) | `button` rows are shipped in the Columns menu (F22) | `toggleButton` rows are shipped in the duration menu ([`Ribbon.xml:285-286`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:285)) |
| Requery unknown | none for the row state; the caption carries the closed value (U3) | `getImage` requery is already relied on by the Columns menu | `getPressed` requery (the original U2) |
| Verdict | **chosen** | **fallback if the owner rejects the gallery** | rejected: more ids and a requery unknown for no extra capability |

**Why the row-shape arithmetic is 81, not 78.** The two `Custom` ids (`SizeCustom`, `Custom`) are
`item` ids today and are not in the 73. A row shape converts them to command ids, so it adds
2 primaries + 9 rows = 11 command ids and retires 4 (`ddnSize`, `ddnMargin`, the two edit boxes):
73 − 4 + 11 = 80 for D-C alone, and 81 with the Format row. The brief's `78` counts the two `Custom`
ids as retained; they are not retained in the command-id set, only in the XML. The `71` is the
D-C-only count with `gallery` excluded from `CommandElements`; the increment-2 record says the pin
must add `gallery` or it silently drops an id, so the honest gallery counts are 73 D-C-only and 74
full.

**Why the gallery is chosen.** It is the only shape that keeps the existing 3-argument handlers and
the existing `getSelectedItemIndex` getters, so the `onAction` set changes by exactly one name and no
row callback is invented. It is a documented menu child (C2) and inherits the drop-down's attributes
(C8). Its cost is one unshipped control type in this repository (U2), which the live gate must
observe; the tick-button rows are the shipped-precedent fallback if the owner will not accept that
risk.

### 6.3 Callback consequences

| Today | After | Why |
|---|---|---|
| `OnSizeChange(control, selectedId, selectedIndex)` | **survives**; the `SizeCustom` branch opens the form instead of `SetCustomSizeMode()` | C7/C8: a gallery's `onAction` has the drop-down's 3-argument shape; the item id is still the preset key |
| `OnMarginChange(control, id, selectedIndex)` | **survives**; the `Custom` branch opens the form instead of `SetMargin(Custom)` | same |
| `GetSize` (`getSelectedItemIndex`) | **survives** as the size gallery's selected-index getter | C8: the gallery inherits `getSelectedItemIndex` |
| `GetMargin` | **survives** as the margin gallery's selected-index getter | same |
| `OnSizeWidthCmChange`, `OnMarginCmChange` | **retired** with the two edit boxes (step 5) | no edit box left to commit |
| — | `OnPageSetupClick(control)` added | the two primaries are `button`s (C1/C5), so one 1-argument handler serves both; it reads `control.Id` to choose the section |
| — | `GetSizeCaptionLabel`, `GetMarginCaptionLabel` added | the closed-state value the drop-downs showed (I4) |

**The `Custom` items.** Today `SizeCustom` calls `SetCustomSizeMode()` and margin `Custom` calls
`SetMargin(Custom)`; both are immediate mode switches. After the change both are gallery items whose
ids reach the same 3-argument handlers, and those handlers open the form; the form's OK applies
`SizePreset=Custom` (with the width) or `Margin=Custom` (with the cm value). `SetCustomSizeMode()` is
no longer called from the ribbon; its behaviour (prefilling Custom with the width the user is looking
at, [`RibbonStateService.cs:1454-1471`](../src/GanttCreator.AddIn/RibbonStateService.cs:1454)) is
preserved by the form's prefill. `SetPreset`/`SetMargin` stay in use: they are what the fixed preset
items call.

**Selected state.** The gallery's `getSelectedItemIndex` returns the current preset's index while the
menu is open; the caption shows it while the menu is closed (I2). `GetSize`/`GetMargin` already
return a valid index in every reachable state, including the no-workbook state
([`GanttRibbonChartTests.cs:644-652`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:644)).
The gallery's `columns="1"` keeps the items in a one-column list, so the menu reads as a list rather
than a grid.

**Gating.** The size gallery carries `GetEnabled` (the shared chart gate), so all five items are live
wherever the group is. The margin gallery carries `GetMarginEnabled` (shared **and not** Custom size),
which preserves today's "a custom size ignores page margins" behaviour; the margin split container and
`btnMarginSetup` carry `GetEnabled`, so the primary is the always-live escape path from the
Custom-size state. The two `Custom` items and the two primaries open the same form; the primary is the
duplicate, because the owner explicitly asked for Custom to open the form (N7). The gallery's items
cannot carry `getEnabled` (I6), so the whole margin gallery is disabled while the size is Custom; the
primary is the way out.

**Explicitly not proposed:** a `dynamicMenu` in either menu (U1), a `comboBox`, or a `checkBox` row.
The gallery is the only new control type in this increment.

### 6.4 The `RibbonState` arms for every new id

The truth table fails open for an unknown id ([`RibbonState.cs:247-258`](../src/GanttCreator.AddIn/RibbonState.cs:247)),
so every new gated control must be named. The two galleries keep their existing ids and arms; the six
new gated ids are added.

| Id | Element | `getEnabled` attribute | `RibbonState.IsEnabled` predicate |
|---|---|---|---|
| `spbThemeSettings` | `splitButton` | `GetEnabled` | `HasActiveWorkbook && SheetInitialised && ActiveSheetIsGanttSheet` |
| `btnCustomStylesEdit` | `button` (menu row) | `GetEnabled` | same |
| `spbSize` | `splitButton` | `GetEnabled` | same |
| `btnSizeSetup` | `button` (primary) | `GetEnabled` | same |
| `ddnSize` | `gallery` (retained id) | `GetEnabled` | same (the existing `SizeDropdown` arm, renamed `SizeGallery`) |
| `spbMargin` | `splitButton` | `GetEnabled` | same |
| `btnMarginSetup` | `button` (primary) | `GetEnabled` | same |
| `ddnMargin` | `gallery` (retained id) | `GetMarginEnabled` | the existing `Margin` arm, renamed `MarginGallery`; the getter narrows with `!IsCustomSize` |

The three menus (`mnuThemeSettings`, `mnuSize`, `mnuMargin`) carry no `getEnabled`, so they have no
arm. The nine gallery items are `item` elements and cannot carry `getEnabled` (C8), so they have no
arm. The `lblSize`/`lblMargin` captions and the two readout labels are `labelControl`s with no
`getEnabled`. The `btnThemeSettings` primary keeps its existing arm. No arm is deleted in this
increment except the two date-split `or` clauses in step 1.

---

## 7. D-D — the Page setup form

### 7.1 Fields, keys and deliberate exclusions

| Field | Control | Settings key | Exists? | Notes |
|---|---|---|---|---|
| Output size | combo of the four presets + `Custom` | `SizePreset` | **yes** | keys and display names from `SizePresets` (F13); an unknown key is refused; `Custom` is constructed, never looked up (F25) |
| Custom width (cm) | numeric, enabled only for `Custom` | `SizeWidthCm` | **yes** | the `SetSizeWidthCm` band: `max(ClampWidth, max(MinimumCm, workableMinimumFromMeasurement))` (F26) |
| Page margin | combo `Narrow`/`Normal`/`Wide`/`Custom` | `Margin` | **yes** | parsed by `GanttPlotMargins.TryParse`; ignored while the size is `Custom` |
| Custom margin (cm) | numeric, enabled only for `Custom` margin | `MarginCm` | **yes** | `0.0`–`10.0`, `DefaultCustomCm = 1.78` (F12); clamped, not refused |
| Measured height (cm) | read-only label | `SizeHeightCm` | **yes** | a measurement cache; displayed, **never written by the form** (F11) |
| Live width (cm) | read-only label | — | derived | shown from `GetPageWidthCm` (F9) |

**No new settings key is required.** `TimeScale`, `PeriodLabelFormat`, `RangePaddingDays`, `PlotStart*`
and `ChartTitle` are chart settings, not page layout, and are out of the form's scope. The keys that
exist and are deliberately **not** in the form are named once here:
`ExportIncludeDataPanel`, `ExportIncludeLegend`, `ShowTitle`, `LegendPosition` and `AlternateBanding`
([`GanttCatalogues.cs:369-380`](../src/GanttCreator.Core/GanttCatalogues.cs:369)). `ExportIncludeDataPanel`
changes the exported canvas width, but it is an export option, not page geometry; a reader who asks
why it is absent gets this sentence.

### 7.2 Behaviour

| Aspect | Decision |
|---|---|
| Modality | `FormBorderStyle.FixedDialog`, `ShowDialog()` on the Excel main STA thread via the Ribbon `onAction` thread, `AcceptButton` = OK, `CancelButton` = Cancel; no `Task.Run`, no `Thread.Sleep` |
| Cancel | mutates nothing: the dialog holds a request object only and never calls the service |
| OK | validates, then performs **one** write; a refused write reports and the stored values stand |
| Validation failure | shown in the dialog's red warning label, dialog stays open (the `ThemeSettingsForm` idiom, F14/F15) |
| Refusal message (writer) | the existing `TryWriteSettings` sentence: `"The plot settings could not be saved. ({Refusal}) The previous value has been kept."` The form does not invent a second message |
| Size `Custom` selected | the margin section disables with the existing sentence's meaning — "A custom size ignores page margins." |
| Height | displayed read-only; never an input |
| Prefill | current `Preset`, `SizeWidthCm`, `Margin`, `MarginCm`; entering `Custom` prefills the width with the live composition width (`GetSizeWidthCm()`, the value `SetCustomSizeMode` adopts) |

### 7.3 One command, four entry points

`OnPageSetupClick(IRibbonControl)` → `RibbonStateService.ShowPageSetupDialog()` reaches the form from
`btnSizeSetup`, `btnMarginSetup`, `SizeCustom` and `Custom`. The two primaries differ only in the
section the form opens on (`PageSetupSection.Size` / `.Margin`), which is a parameter of the same
service method, not a second command. The `Custom` items reach the form through the existing
`OnSizeChange`/`OnMarginChange` handlers, which pass the same section. The Size primary and the
`SizeCustom` item both open the Size section; the Margin primary and the `Custom` item both open the
Margin section. The duplication is the owner's explicit "custom opening a form" requirement.

### 7.4 The apply path, exactly

`ApplyPageSetup(PageSetupRequest request)` is the only writer. It performs the sequence every existing
layout setter performs, plus the restore the review requires:

1. **Snapshot** the whole state: `RibbonState snapshot = _state;`.
2. **Validate and build the preset.**
   - `SizeKey` equal to `SizePresets.CustomKey` (`"Custom"`) → `SizePresets.Custom(CustomSizeCm.FromClampedWidth(clampedWidth))`.
   - otherwise `SizePresets.ByKey(sizeKey)`; `null` is a validation failure (unknown key), not a fallback.
   - For `Custom`, the width clamp is `SetSizeWidthCm`'s: `PlotMeasurement measurement = MeasurePlot(_hiddenColumns); double minimumCm = measurement.Measured ? measurement.WorkableMinimumWidthPt / (10.0 * SizePresets.PointsPerMillimetre) : CustomSizeCm.MinimumCm; double clampedWidth = Math.Max(CustomSizeCm.ClampWidth(request.WidthCm), Math.Max(CustomSizeCm.MinimumCm, minimumCm));`.
   - `GanttPlotMargins.TryParse(marginKey, out margin)`; an unknown key is a validation failure.
   - `double clampedMargin = Math.Clamp(request.MarginCm, GanttPlotMargins.MinimumCustomCm, GanttPlotMargins.MaximumCustomCm);` a non-finite value falls back to `DefaultCustomCm`.
3. **Apply all fields in one logical mutation.**
   - `Preset = preset`, `IsCustomSize = SizePresets.IsCustom(preset)`.
   - For a fixed preset: `SizeWidthCm` keeps the stored custom-width cache (the `SetPreset` behaviour); `Margin`/`MarginCm` take the validated request values.
   - For `Custom`: `SizeWidthCm = clampedWidth`; `Margin`/`MarginCm` keep the snapshot values, because a custom size ignores page margins.
4. **Re-measure once:** `_state = WithMeasurement(_state, MeasurePlot(_hiddenColumns));`.
5. **Write once:** `bool persisted = TryPersistPlotLayout();` — one call, one `TryWriteSettings`, one writer invocation (or one `WriteChartSettings` on a non-default chart).
6. **On refusal:** `_state = snapshot;` and return `false`. `TryWriteSettings` has already presented the existing sentence and written the technical record (F15); the form's write seam returns `false` and the dialog closes, exactly as `ThemeSettingsForm` does on a refused write (F14). The ribbon is repainted from the restored snapshot by the `Invalidate()` in step 7.
7. **Repaint:** `Invalidate();` in both outcomes, so the captions and readouts show the stored values after a refusal and the new values after a success. The success path's `ScheduleAutomaticRefresh()` is the one `TryWriteSettings` already performs; no second refresh is scheduled.
8. **Return** `persisted`.

The form's `Func<PageSetupRequest, bool>? write` seam is the same shape as `ThemeSettingsForm`'s
(F14): the dialog calls it on OK, and a `false` closes the dialog with the refusal already reported by
`TryWriteSettings`. The service injects `ApplyPageSetup`; the dialog's own tests construct it without a
writer and use `SetValidatedRequestForTesting`.

---

## 8. Read-only labels and the two retirements

`edtSizeWidthCm` and `edtMarginCm` become read-only projections, stacked with `lblPlotHeight` in
`boxPlotReadouts`:

| Today | After |
|---|---|
| `lblSizeWidth` "Width" + `edtSizeWidthCm` (editable in Custom, readout otherwise) + `lblSizeWidthUnit` "cm" | `lblPlotWidth` with `getLabel="GetPlotWidthLabel"` → `W 29.70 cm` |
| `lblPlotHeight` with `getLabel="GetPlotHeightLabel"` → `H 21.00 cm` | unchanged, stacked below |
| `edtMarginCm` + `lblMarginUnit` "cm" | **no replacement control**: the margin value is projected by `lblMargin`'s caption (`Margin: Custom (1.50 cm)`) and edited in the form |

**The margin caption is the replacement control, at no extra cost.** `lblMargin` already exists and
already sits beside the margin split; adding `getLabel="GetMarginCaptionLabel"` is one attribute and
one getter, and the same getter is required to keep the closed-state value visible (I4). A separate
read-only `lblPlotMarginCm` would duplicate the caption and add a second line to the row, so it is
**not** adopted. The capability "see the custom margin" is preserved by the caption; the capability
"type the custom margin" moves into the form. This is the owner-approved narrowing of AC1.

`GetPlotWidthLabel` is two lines reusing `FormatDimension` and the existing `GetPageWidthCm` (F9). The
`cm` units move inside the two projections, so `lblSizeWidthUnit` and `lblMarginUnit` retire as layout
labels (not command ids).

---

## 9. Capability inventory and preservation proof

One row per capability; "closed" = visible while the control is not open.

| # | Capability | Today | After | Closed-state value | Verdict |
|---|---|---|---|---|---|
| 1 | Choose a page preset (4) | `ddnSize` items, 2 clicks | `ddnSize` gallery items, 2 clicks | caption `GetSizeCaptionLabel` | **preserved** |
| 2 | See the current page preset while closed | `ddnSize` face | `lblSize` projection | yes | **preserved** |
| 3 | Enter Custom size and set its width | `SizeCustom` item → `SetCustomSizeMode()` (1 click), then type in `edtSizeWidthCm` | `SizeCustom` item → form → OK (open, edit, OK) | caption shows `Custom`; width readout shows the stored cm | **preserved, flow changed** |
| 4 | See the live page width | `edtSizeWidthCm` disabled readout | `lblPlotWidth` | yes | **preserved** |
| 5 | See the measured height | `lblPlotHeight` | unchanged | yes | **preserved** |
| 6 | Choose a margin preset (3) | `ddnMargin` items | `ddnMargin` gallery items | caption `GetMarginCaptionLabel` | **preserved** |
| 7 | See the current margin while closed | `ddnMargin` face | `lblMargin` projection | yes | **preserved** |
| 8 | Enter Custom margin and set its cm | `Custom` item + `edtMarginCm` | `Custom` item → form → OK | caption shows `Custom (n.nn cm)` | **preserved, flow changed** |
| 9 | Margin presets are ignored while the size is Custom | whole margin drop-down disabled | margin gallery disabled; margin split/primary stay live | n/a | **improved** (the primary is the escape path) |
| 10 | Open Theme settings | `btnThemeSettings`, 1 click | split primary, 1 click | n/a | **preserved** |
| 11 | Manage (create/rename/delete) custom styles | inside Theme settings, 1 click then a tab | same, or 2 clicks via the new menu row | n/a | **preserved** |
| 12 | Assign a custom style to the selected row | `ddnCustomStyle`, closed face shows the key | unchanged | yes | **preserved** |
| 13 | Choose chart start/finish date | picker button, 1 click | unchanged (revert) | n/a | **preserved** |
| 14 | Derive dates from the data | `Auto` check box, tick visible | unchanged (revert) | yes | **preserved** |
| 15 | Type a start/finish date | `edtPlot*Date` | unchanged | yes | **preserved** |

**Genuinely gone (escalated rather than hidden):** nothing user-facing. Two *interaction* costs are
real and accepted by the brief: entering Custom size or Custom margin, and editing the custom width or
margin, now costs open → edit → OK instead of a click or an in-place keystroke, and the plot no longer
redraws until OK. These are recorded here, in the work-item append and in the risk table (R2/R3);
they are not reversible by a later "tidy-up" because the control is gone.

**Gone but not user-facing:** `edtSizeWidthCm`, `edtMarginCm`, `GetSizeWidthCm`,
`GetSizeWidthCmEnabled`, `GetMarginCm`, `GetMarginCmEnabled`, `OnSizeWidthCmChange`,
`OnMarginCmChange`, plus the four `RibbonControlIds` constants for the date splits (revert) and the
two edit-box constants. `GetSize`, `GetMargin`, `OnSizeChange` and `OnMarginChange` **survive**; the
two galleries keep the `ddnSize`/`ddnMargin` ids. Each retired id is deleted with its control, so a
stale reference is a compile error (the repository's stated pattern).

---

## 10. Contract impact

### 10.1 Final arithmetic, exact sets and step baselines

**Today (verified):** 73 command ids, 46 `onAction`, 4 `onChange`, 85 gate map (73 + 12 splits),
12 splits, 46 ordered-pin entries, 32 glyph entries.

**Final state (gallery shape):**

| Baseline | Today | Retired | Added | Final | Notes |
|---|---|---|---|---|---|
| Command ids | 73 | `edtSizeWidthCm`, `edtMarginCm` (−2) | `btnSizeSetup`, `btnMarginSetup`, `btnCustomStylesEdit` (+3) | **74** | `ddnSize`/`ddnMargin` retained as gallery ids; the 9 preset/Custom ids stay `item`s |
| `onAction` names | 46 | none | `OnPageSetupClick` (+1) | **47** | `OnSizeChange`/`OnMarginChange` survive |
| `onChange` names | 4 | `OnMarginCmChange`, `OnSizeWidthCmChange` (−2) | none | **2** | the two date boxes keep theirs |
| Gate map | 85 | 2 edit boxes + 2 date splits (−4) | 3 primaries + 3 splits (+6) | **87** | the two galleries keep their gate entries |
| Splits | 12 | `spbPlotStart`, `spbPlotFinish` (−2) | `spbThemeSettings`, `spbSize`, `spbMargin` (+3) | **13** | primary remains `button` for all 13 |
| Galleries | 0 | none | `ddnSize`, `ddnMargin` (2, ids retained) | **2** | element type change only; `columns="1"` |
| Gallery items | 9 `item` ids (in the two dropDowns) | none | 9 (moved into the galleries) | **9** | the durable preset ids, unchanged |
| Ordered `getEnabled` pin | 46 | 2 edit boxes (−2) | 1 Format row + 2 primaries (+3) | **47** | the two galleries are 1:1 id replacements once `gallery` joins the query; the pin groups by element type, not document order |
| Keytips | no count pinned | `MC`, `SW` released (2) | `SU`, `MU`, `TC` added (3) | no count | the galleries keep `SZ`/`M`; the pin asserts presence/uniqueness/length only |
| Glyph catalogue | 32 | none (the retired controls had no glyph) | `btnCustomStylesEdit`, `btnSizeSetup`, `btnMarginSetup` (+3) | **35** | the galleries and their items carry no picture |

**Exact added and retired sets.**

- **Retired command ids (2):** `edtSizeWidthCm`, `edtMarginCm`.
- **Added command ids (3):** `btnCustomStylesEdit`, `btnSizeSetup`, `btnMarginSetup`.
- **Retained-as-gallery ids (2):** `ddnSize`, `ddnMargin` (element type change; no id retirement).
- **Retired `onAction` (0):** `OnSizeChange`, `OnMarginChange` survive.
- **Added `onAction` (1):** `OnPageSetupClick`. (`btnCustomStylesEdit` reuses `OnThemeSettingsClick`, already in the 46 — [`RibbonLayoutContractTests.cs:137`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:137).)
- **Retired `onChange` (2):** `OnSizeWidthCmChange`, `OnMarginCmChange`.
- **Splits removed (2):** `spbPlotStart`, `spbPlotFinish`.
- **Splits added (3):** `spbThemeSettings`, `spbSize`, `spbMargin`.
- **Retired gate entries (4):** the two edit boxes + the two date splits.
- **Added gate entries (6):** the three primaries + the three splits.
- **Galleries added (2):** `ddnSize`, `ddnMargin` (ids retained).

**The row-shape alternative, for comparison:** 73 − 4 + 12 = **81** command ids; 46 − 2 + 3 = **47**
`onAction`; 4 − 2 = **2** `onChange`; 85 − 6 + 15 = **94** gate map; 13 splits; 12 added command ids
(the Format row, the two primaries and the nine rows). The gallery saves **7** command ids and **7**
gate-map entries, and keeps the two 3-argument handlers.

**Step-by-step baselines (what each commit must show):**

| After step | Commands | `onAction` | `onChange` | Gate map | Splits | Galleries | Ordered pin |
|---|---|---|---|---|---|---|---|
| 1. Revert | 73 | 46 | 4 | **83** | **10** | 0 | 46 |
| 2. Format | 74 | 46 | 4 | **85** | 11 | 0 | 47 |
| 3. Chart splits (gallery) | **76** | **47** | 4 | **89** | 13 | 2 | **49** |
| 4. Page setup form | 76 | 47 | 4 | 89 | 13 | 2 | 49 |
| 5. Read-only labels/retirements | **74** | 47 | **2** | **87** | 13 | 2 | **47** |

The intermediate step 3 numbers are the review's correction applied to the gallery shape: the two
edit boxes still ship, so they still count; the two primaries are added; the two galleries are id
replacements. The original plan's "81 / 47 / 94 / 13" at step 3 was the row shape with the edit boxes
already retired; it is not this plan's intermediate state.

### 10.2 Facts that move, and why none is weakened

| Fact | Site | Action | Why it is equivalent-or-stronger |
|---|---|---|---|
| `Every_command_keeps_its_id` | [`RibbonLayoutContractTests.cs:309-318`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:309) | baseline rewritten to 74; `CommandElements` gains `gallery` | set equality over 74 ids plus the existing delete/rename positive controls; a retired id that reappears and an added id that vanishes both fail |
| `Every_callback_name_is_retained_and_resolves` | [`RibbonLayoutContractTests.cs:349-380`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:349) | baseline rewritten to 47/2; gallery rules added to `RibbonCallbackSignatureTests` | same set-equality + resolution check; the gallery's 3-argument `onAction` and 1-argument `getSelectedItemIndex` are now bound by the signature gate |
| `Every_control_and_split_container_keeps_its_gate_attribute` | [`RibbonLayoutContractTests.cs:401-409`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:401) | baseline rewritten to 87 | same `id|attribute` equality; the two galleries and three splits are named |
| `Every_split_button_is_one_primary_plus_one_non_empty_menu` | [`RibbonLayoutContractTests.cs:480-501`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:480) | count 12 → 13 | unchanged assertions |
| `The_date_rows_keep_the_picker_direct_and_put_auto_in_its_menu` | [`RibbonLayoutContractTests.cs:451-478`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:451) | **replaced** (step 1) | new fact pins the four siblings **and** the absence of any split in `boxChartDates` — stronger |
| `The_date_splits_stay_enabled_while_auto_is_checked` | [`RibbonStateGateTests.cs:106-136`](../tests/GanttCreator.AddIn.Tests/RibbonStateGateTests.cs:106) | **replaced** (step 1) | new fact pins the surviving auto/picker state pair and the absence of the container |
| `Chart_group_declares_the_time_scale_dropdown` | [`GanttRibbonChartTests.cs:126-128`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:126) | **replaced** by `Chart_group_declares_the_time_scale_dropdown_and_the_two_size_galleries` | asserts exactly one `dropDown` (`ddnPlotTimeScale`) and the two galleries `ddnSize`/`ddnMargin` in the Chart group; the old fact's "three dropDowns" is no longer true |
| `The_size_dropdown_items_are_the_size_preset_catalogue_in_order` | [`GanttRibbonChartTests.cs:661-674`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:661) | **replaced** by `The_size_gallery_items_are_the_size_preset_catalogue_in_order` | reads the gallery's `item` children and asserts the same order, including `SizeCustom` |
| `Ribbon_declares_getEnabled_on_each_control_exactly_once` | [`GanttRibbonXmlTests.Callbacks.cs:151-196`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.Callbacks.cs:151) | id list updated | names `MarginGallery`, `SizeGallery`, `MarginCm`, `SizeWidthCm` (until step 5), the new primaries/splits and the Format row; the exactly-once assertion is unchanged |
| `Chart_commands_are_disabled_when_another_sheet_is_active` | [`RibbonStateSnapshotTests.cs:390-392`](../tests/GanttCreator.AddIn.Tests/RibbonStateSnapshotTests.cs:390) | assertions retargeted | asserts the new galleries/splits/primaries are disabled on a non-Gantt sheet, plus the existing controls |
| `Margin_and_width_gates_are_disabled_when_the_active_sheet_is_not_the_gantt_sheet` | [`RibbonStateGateTests.cs:207-223`](../tests/GanttCreator.AddIn.Tests/RibbonStateGateTests.cs:207) | **retargeted, not deleted** | the 2026-12-02 live-defect guard: asserts `GetMarginEnabled` and `GetEnabled(MarginGallery)` are false on a non-Gantt sheet, the margin split/primary are false, and the width gate's successor (`lblPlotWidth` is not gated) is unaffected; after step 5 the two edit-box getters retire and the gallery/split assertions carry the guard |
| `Chart_size_column_declares_dimensions_presets_and_margin` | [`GanttRibbonChartTests.cs:147`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:147) | **replaced** by `Chart_size_column_declares_size_and_margin_splits_and_live_readouts` | asserts both split shapes, both galleries, both caption projections, both readout labels, and the absence of any `editBox` in the column — strictly more |
| `The_format_group_holds_title_theme_and_custom_style` | [`RibbonLayoutContractTests.cs`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs) (increment-2 fact) | **replaced** by `The_format_group_has_two_columns_one_carrying_the_theme_split` | pins both columns, the dissolved `boxFormatRows`, the split row and the unchanged custom-style drop-down |
| `Every_margin_item_id_lands_on_its_own_index` / `Every_size_item_id_lands_on_its_own_index` | [`RibbonDropdownContractTests.cs:61`](../tests/GanttCreator.AddIn.Tests/RibbonDropdownContractTests.cs:61), [`:93`](../tests/GanttCreator.AddIn.Tests/RibbonDropdownContractTests.cs:93) | retargeted at the galleries' items | the gallery's `getSelectedItemIndex` and `onAction` still use the item ids; the facts read `gallery` descendants instead of `dropDown` descendants and prove id acceptance **and** projection |
| `OnSizeChange_*`, `OnMarginChange_*` facts | various | **kept**; the `Custom` branch assertions updated | the callbacks survive; the new assertion is that `SizeCustom`/`Custom` open the form, not that they switch mode |
| `OnMarginCmChange_*`, `OnSizeWidthCmChange_*`, `GetSizeWidthCmEnabled` facts | various | **deleted with their controls** (step 5) | the subject no longer exists; the successor facts cover the form's width/margin validation and the caption projections |
| `RibbonValueContractTests` / `GanttRibbonXmlTests` getter facts | [`RibbonValueContractTests.cs:52-56`](../tests/GanttCreator.AddIn.Tests/RibbonValueContractTests.cs:52), [`GanttRibbonXmlTests.cs:623-624`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:623) | retargeted to `GetPlotWidthLabel`/`GetMarginCaptionLabel` | never-throws and non-null now asserted for the labels the ribbon actually serves |
| `The_size_dropdown_carries_no_glyph` | [`RibbonGlyphAssetsTests.cs:186-203`](../tests/GanttCreator.AddIn.Tests/RibbonGlyphAssetsTests.cs:186) | **deleted by name**, replaced by `The_size_and_margin_primaries_carry_a_glyph_and_every_menu_row_carries_no_picture` | pins the new ruling (the primaries carry `GetGlyph`; the galleries/items carry no `image`/`imageMso`) instead of the vacuous "a menu has no image" |
| `RibbonStateGateTests` no-chart trio | [`RibbonStateGateTests.cs`](../tests/GanttCreator.AddIn.Tests/RibbonStateGateTests.cs) | retargeted to `spbSize`/`spbMargin` and the two galleries | asserts the new containers and galleries are disabled with no chart |
| `RibbonCallbackSignatureTests` | [`RibbonCallbackSignatureTests.cs:45-76`](../tests/GanttCreator.AddIn.Tests/RibbonCallbackSignatureTests.cs:45) | `gallery` rules added | `gallery.getSelectedItemIndex` = `(control)`; `gallery.onAction` = `(control, string, int)`; the gate fails if the XML declares the wrong arity |

### 10.3 AC1 and AC7 narrowing to record

The brief authorises retiring `edtSizeWidthCm` and `edtMarginCm`. The gallery shape **retains**
`ddnSize` and `ddnMargin` as gallery ids, so the AC1 narrowing is **two** command ids, not four:
`edtSizeWidthCm` and `edtMarginCm` retire; `btnSizeSetup`, `btnMarginSetup` and `btnCustomStylesEdit`
arrive; the other 71 command ids remain; the 9 preset/Custom ids stay `item`s. No `onAction` name
retires (`OnSizeChange`/`OnMarginChange` survive as the galleries' 3-argument handlers); the two
edit-box `onChange` names retire. This is the smallest AC1 narrowing the brief permits, and it is
recorded in the work-item append rather than hidden inside "no test weakened". No threshold is
loosened, no coverage exclusion is added, and every deletion is named in §10.2.

AC7's "no test is deleted" is narrowed in the same breath: the facts whose subject no longer exists
(the two edit-box `onChange` facts and `GetSizeWidthCmEnabled`) are deleted and named; every other
fact is replaced by an equivalent-or-stronger one; no threshold is loosened. The 2026-12-02
margin/width gate guard is **retargeted, not deleted**, and its replacement assertion is stated in
§10.2.

---

## 11. New ids and constants

Naming rule, unchanged from the document: `spb` + subject for a split container, `mnu` + subject for
its menu, `btn` + action for a command, `lbl` + subject for a caption/readout, `box` + layout for a
layout container. Row ids are **the durable catalogue keys**, never a second list.

```csharp
internal const string ThemeSettingsSplit = "spbThemeSettings";
internal const string ThemeSettingsMenu  = "mnuThemeSettings";
internal const string CustomStylesEdit   = "btnCustomStylesEdit";
internal const string SizeSplit          = "spbSize";
internal const string SizeMenu           = "mnuSize";
internal const string SizeSetup          = "btnSizeSetup";
internal const string SizeGallery        = "ddnSize";      // renamed from SizeDropdown; id retained
internal const string MarginSplit        = "spbMargin";
internal const string MarginMenu         = "mnuMargin";
internal const string MarginSetup        = "btnMarginSetup";
internal const string MarginGallery      = "ddnMargin";    // renamed from Margin; id retained
internal const string PlotWidthLabel     = "lblPlotWidth";
internal const string SizeCustomItem     = "SizeCustom";   // kept: a gallery item, not a command
```

Layout containers (`boxFormatTheme`, `boxPlotReadouts`) are named in the XML and in the pins but need
no constant unless a getter reads them (none does). The five size items are `SizePresets.All`'s four
keys plus `SizeCustom`; the four margin items are the three preset names plus `Custom`. The
`GanttPlotMargin` enum has **four** names including `Custom` (F12), so the sentence is "the three
preset names, with `Custom` excluded" — the items are static and pinned by
`The_size_gallery_items_are_the_size_preset_catalogue_in_order` and the margin equivalent.

**Renamed (same string value):** `SizeDropdown` → `SizeGallery`, `Margin` → `MarginGallery`. This is a
compile-time rename only; the Ribbon ids are unchanged, so the truth-table arms and the gate map keep
their entries. **Deleted:** `PlotStartDateSplit`, `PlotStartDateMenu`, `PlotFinishDateSplit`,
`PlotFinishDateMenu` (step 1), `SizeWidthCm` (`edtSizeWidthCm`), `MarginCm` (`edtMarginCm`) (step 5).
`PlotHeight`, `ThemeSettings`, `ChartTitle`, `SizeCustomItem` stay.

---

## 12. Form design — seams, validation and tests

### 12.1 Types

| Type | Shape |
|---|---|
| `PageSetupRequest` (Core-free, AddIn) | immutable record: `SizeKey`, `WidthCm`, `MarginKey`, `MarginCm`; `static bool TryValidate(PageSetupRequest request, out PageSetupRequest? normalised, out string? message)`; reuses `SizePresets.ByKey`, `SizePresets.Custom`, `GanttPlotMargins.TryParse`, `CustomSizeCm.ClampWidth`, `CustomSizeCm.MinimumCm`, `GanttPlotMargins.MinimumCustomCm`/`MaximumCustomCm` |
| `PageSetupForm : Form` | `internal PageSetupForm(PageSetupRequest request, Func<PageSetupRequest, bool>? write = null)`; `GetValidatedRequest()`; `SetValidatedRequestForTesting(PageSetupRequest?)`; `bool WroteRequest { get; }`; `PageSetupSection Section { get; init; }` |
| `RibbonStateService` additions | `internal bool ShowPageSetupDialog(PageSetupSection section = PageSetupSection.Size)`; `protected virtual DialogResult ShowPageSetupDialog(PageSetupForm dialog)`; `internal bool ApplyPageSetup(PageSetupRequest request)` — the sequence in §7.4 |

`ApplyPageSetup` is the only writer: it reuses the existing single layout write (F10), so no new
key-set, no second writer and no per-chart special case is invented. It calls `MeasurePlot`,
`WithMeasurement`, `TryPersistPlotLayout` and `Invalidate` exactly as the existing setters do.

### 12.2 Driving it in tests without a UI thread

| Test | Mechanism |
|---|---|
| Request validation | call `PageSetupRequest.TryValidate` directly; no control is constructed; include a positive control for an unknown size key and an unknown margin key |
| Command path (OK) | subclass the service, override `ShowPageSetupDialog(PageSetupForm)` to call `SetValidatedRequestForTesting(request)` and return `DialogResult.OK`; assert exactly one `IConfigCatalogueWriter.WriteSettings`/`WriteChartSettings` call carrying `SizePreset`, `SizeWidthCm`, `Margin`, `MarginCm` |
| Command path (Cancel) | override returns `DialogResult.Cancel`; assert `Times.Never` on the writer |
| Refused write | writer returns `ConfigWriteOutcome.Refused(...)`; assert one report through the error presenter, `ApplyPageSetup` returns false, and `GetPreset()`/`GetMargin()` still return the **stored** values (the snapshot restore) |
| Custom construction | a `Custom` request produces a `SizePresets.Custom` preset, not a `ByKey` null; the width is the measured workable-minimum clamp |
| Form wiring | `RunOnStaThread` + `form.CreateControl()` exactly as `ThemeSettingsFormTests` does, asserting field enable/disable when `Custom` is selected, and the height label is read-only |
| No UI-thread default | the production override is `dialog.ShowDialog()`, so nothing in the command path constructs a window in a headless test |

---

## 13. Ordered implementation steps

Each step leaves a loadable document and a green suite. **D-A lands alone first**; the form is the
last behaviour-bearing step; the final step is the mechanical retirement.

| Step | Change | State after | Gates |
|---|---|---|---|
| **1. Revert (D-A)** | XML siblings restored with their exact original attributes; four `RibbonControlIds` deleted; two `RibbonState` `or` clauses deleted; gate map −2 (85 → 83); split count 12 → 10; the two increment-2 facts replaced by the successor facts; the XML comment records the revert; `docs/REPO-MAP.md:368-379` updated | pre-increment-2 surface, loadable | `dotnet test …~RibbonLayoutContractTests`; `~RibbonStateGateTests`; `~GanttRibbonChartTests`; `verify-quick.ps1` |
| **2. Format (D-B i)** | `boxFormatRows` dissolved; `boxFormatTheme` column with `spbThemeSettings` + `mnuThemeSettings` + `btnCustomStylesEdit`; three constants added; `btnCustomStylesEdit` added to the shared gate arm and the gate map; the Format pin rewritten; split count 10 → 11; ordered pin 46 → 47; glyph catalogue 32 → 33 | two Format columns, theme split live, custom style unchanged | same commands |
| **3. Chart splits (D-C, gallery)** | `ddnSize`/`ddnMargin` become galleries (ids retained); `spbSize`/`spbMargin` added; `btnSizeSetup`/`btnMarginSetup` added with `OnPageSetupClick` (temporary body: `control.Id` → `SetCustomSizeMode()` / `SetMargin(Custom)`); `SizeGallery`/`MarginGallery` constants replace `SizeDropdown`/`Margin`; `GetMarginEnabled`/`GetMarginCmEnabled`/`GetSizeWidthCmEnabled` retargeted to the new constants; `RibbonState` arms added; gate map 85 → 89; split count 11 → 13; ordered pin 47 → 49; glyph catalogue 33 → 35 | the final shape with the old Custom semantics; every control resolves; every step compiles | as above, plus `~RibbonDropdownContractTests`; `~RibbonCallbackSignatureTests` |
| **4. Page setup form (D-D)** | `PageSetupRequest`, `PageSetupForm`, `ShowPageSetupDialog`, `ApplyPageSetup`; `OnPageSetupClick` retargeted to the form (section chosen by `control.Id`); `OnSizeChange`/`OnMarginChange` retargeted so `SizeCustom`/`Custom` open the form; form and command facts added | the final semantics: Custom opens the form, one write per OK, refusal restores | as above, plus the new form/command facts |
| **5. Read-only labels and retirements** | `edtSizeWidthCm`/`edtMarginCm` deleted with `lblSizeWidth`/`lblSizeWidthUnit`/`lblMarginUnit`; `lblPlotWidth` added in `boxPlotReadouts` with `GetPlotWidthLabel`; `GetSizeWidthCm`/`GetSizeWidthCmEnabled`/`GetMarginCm`/`GetMarginCmEnabled`/`OnSizeWidthCmChange`/`OnMarginCmChange` deleted; `onChange` pin 4 → 2; `lblSize`/`lblMargin` become projecting captions; the chart fact rewritten; the keytip pin updated; `docs/REPO-MAP.md` updated for the final surface | 74 command ids, 47 `onAction`, 2 `onChange`, 87 gate map, 13 splits, 2 galleries | full `verify-quick.ps1`, then `verify.ps1` on a clean tree |

**Why step 3 is green.** The two `Custom` items are gallery items served by the existing
`OnSizeChange`/`OnMarginChange` handlers, so they resolve in step 3. The two primaries get
`OnPageSetupClick` in step 3 with a temporary body that chooses `SetCustomSizeMode()` or
`SetMargin(Custom)` from `control.Id`; step 4 replaces that body with the form. No step introduces a
control whose callback is missing, and no step reads a deleted constant: the two dropDown ids are
retained as gallery ids, and the two edit-box constants are deleted only in step 5 with their last
readers.

**Why the intermediate baselines are what they are.** Step 3 still ships the two edit boxes, so it
counts them; it adds the two primaries; the two galleries are id replacements. That is
76 commands, 47 `onAction` (the temporary `OnPageSetupClick` is already named), 4 `onChange`,
89 gate map, 13 splits, 2 galleries, 49 ordered-pin entries. Step 5 retires the two edit boxes:
74 / 47 / 2 / 87 / 13 / 2 / 47.

---

## 14. Risks, and what only a live Excel host can prove

| # | Risk | Mitigation |
|---|---|---|
| R1 | **`gallery` in a split menu** is a control type this repository has never shipped. A host that renders it wrongly makes Size and Margin unusable. | The gallery is a documented `MenuRegular` child (C2) and inherits the drop-down's callbacks (C8); the live gate opens both menus and observes the selected item. Fallback: the shipped tick-button rows at 81 ids (step 3 can be re-cut without touching the form). |
| R2 | **Fluidity.** Every custom width/margin edit now costs a modal round trip; a user iterating on a page width will feel it. | Accepted by the brief and recorded; the form keeps OK as the only write, so an accidental click cannot save a half-typed value. |
| R3 | **The command-id baseline rises** from 73 to 74 (not to 81). A reviewer expecting 71 will read the +1 as scope creep. | §10.1 enumerates every addition and retirement; the 71 is the blind-pin D-C-only figure, and the increment-2 record explains why the pin must count `gallery`. |
| R4 | The gallery's selected item may not be re-queried when the menu opens (U3), so a row could show a stale selection until an invalidation. | The caption carries the closed-state value; the menu is repainted on every click (the duration/Columns repaint precedent); the live gate observes it after a preset change. |
| R5 | **The Chart group height changes.** After D-A the date rows are normal; after D-C the two size rows are `large` splits. The final group has three large rows (`spbSize`, `spbMargin`, `spbDurationMode`) and two normal date rows. | The live gate measures the group height at 1366/1920/2560 and records it; D3-7 records the owner's acceptance. The two unit labels and the margin box leave the column, so the width is also re-measured. |
| R6 | The form writing through `TryPersistPlotLayout` also rewrites `SizeHeightCm`/`TimeScale` from the snapshot. | This is the existing behaviour of every layout commit (F10) and the values are the current ones; a per-chart override is routed by the existing writer. |
| R7 | `dynamicMenu` (option ii) is attempted later without the spike and fails only in the host. | U1 is recorded as a hard unknown; any design must cite a live-host result first. |

**Only a live host can prove:** that the tab loads with 13 splits; that both new menus open with a
correctly selected gallery item; that the theme split's menu row opens the dialog and the
custom-style drop-down below it still assigns; that the form opens from four entry points on the
Ribbon `onAction` thread and that OK writes once; that a refused write reports **and** restores the
ribbon to the stored values; that the stacked readouts render without growing the Chart group beyond
the accepted height; and the measured group widths and heights at 1366/1920/2560 px.

---

## 15. Decisions required from the owner

| # | Decision | Options and cost | Recommendation |
|---|---|---|---|
| **D3-1** | Custom-style projection form (the brief's "if possible") | (a) keep `ddnCustomStyle` as a `dropDown` below the split and give the split one "Custom styles..." row — legal, no callback change, **not** literally a split menu, and the row duplicates the primary; (b) `dynamicMenu` projecting the keys — the only literal match, but `getContent`'s return dialect is unverified (U1) and it retires `ddnCustomStyle`; (c) menu row only, drop-down removed — loses per-row assignment; (d) no theme split yet — 0 new ids, does not answer the split request | **(a) now**, with the duplicate recorded; (b) behind a host spike and its own work item; (d) if the owner rejects the duplicate |
| **D3-2** | Size and Margin shape | (a) the **gallery** in each menu — 74 full command ids, 47 `onAction`, 2 `onChange`, 87 gate map, 13 splits, existing 3-argument handlers, one unshipped control type; (b) the shipped `button` rows with a tick image — 81 full ids, 1-argument row handlers, 2 image getters, no gallery risk; (c) the `toggleButton` rows — 81 ids and the `getPressed` requery unknown | **(a)** — it is the cheapest documented shape and keeps the callbacks; (b) is the fallback if the owner rejects the gallery |
| **D3-3** | The form's field set | (a) size preset + custom width + margin preset + custom margin, with the measured height read-only; (b) also expose the height as an input; (c) also fold in the time scale | **(a)** — no new key; (b) contradicts "`SizeHeightCm` is never an input"; (c) makes the form a second Chart group |
| **D3-4** | Retire `edtSizeWidthCm` and `edtMarginCm` (AC1 narrowing) | (a) yes — typing moves into the form, the width keeps a read-only label, the margin keeps a caption projection; **two** command ids go, not four, because the gallery keeps `ddnSize`/`ddnMargin`; (b) keep the boxes and the form, accepting two ways to edit one value | **(a)** — the brief asks for it; the explicit narrowing is recorded in the work item |
| **D3-5** | Two primaries, two labels | (a) "Size setup..." and "Margin setup...", each opening the same form on its own section; (b) both labelled "Page setup..." | **(a)** — the user can tell them apart; no contract impact either way. The `SizeCustom`/`Custom` items open the same form, so the primary is the duplicate (N7) |
| **D3-6** | Row shape: gallery vs tick rows vs toggle rows | **Resolved by this plan: gallery.** The owner's remaining choice is D3-2(a) vs (b); the 81-vs-71 framing is withdrawn because it compared the row shape's full cost with the gallery's blind-pin D-C-only cost | **(a)** |
| **D3-7** | Does the owner accept the Chart group's height change (three large rows after D-A/D-C, measured at 1366/1920/2560)? | (a) yes, record the measured height; (b) no, keep the size rows as drop-downs (D3-2(b)/(c) fallback) | **(a)**, measured before sign-off |

---

## 16. Out of scope

- Any change to the Data, Outline, Sheet, Export or Diagnostics groups.
- Any change to `RibbonState.IsVisible`, any group's `getVisible` predicate, or the eight-group set.
- Any new settings key, schema version, catalogue row or migration.
- Any new Core type; `SizePreset.DisplayName`, `SizePresets.Custom` and `GanttPlotMargins` are used as
  they are.
- Any refactor of `ThemeSettingsForm`, `ChartTitleForm`, the settings writer,
  `ExcelConfigCatalogueWriter` or the per-chart override routing.
- Any `dynamicMenu`, `comboBox`, or `checkBox`-as-menu-row shape. The `gallery` is in scope **only**
  for the two Size/Margin menus; no other group gains a gallery.
- The increment-1 and increment-2 live-Excel gates; both remain owed and neither is discharged here.
- `docs/STATUS.md` (the implementer updates it when the increment closes).

---

## Appendix — verification performed for this plan

Read-only: the work item, the increment-1 plan and implementation review, the increment-2 plan and its
review, `Ribbon.xml`, `RibbonControlIds.cs`, `RibbonState.cs`, `GanttRibbon.Callbacks.cs`,
`RibbonStateService.cs`, `RibbonStateService.State.cs`, `ThemeSettingsForm.cs`,
`ThemeSettingsForm.Handlers.cs`, `GanttWorkbookSettings.cs`, `GanttCatalogues.cs`, `PlotMargins.cs`,
`SizePreset.cs`, `RibbonGlyphCatalog.g.cs`, the six ribbon test files named above,
`RibbonDropdownContractTests.cs`, `RibbonCallbackSignatureTests.cs`, `RibbonValueContractTests.cs`,
`scripts/gen-ribbon-glyphs.ps1`, `scripts/check-ribbon-glyphs.ps1`, `docs/00-PONYTAIL.md`,
`docs/REPO-MAP.md`, `AGENTS.md`, and the Microsoft Learn pages cited in §3. The `MenuRegular`,
`GalleryRegular`, `SplitButtonRegular`, `DynamicMenuRegular` and 2007 Part 3 pages were fetched on
2026-12-08 for this revision. No build, test, script or Office host was run.
