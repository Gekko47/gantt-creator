# Ribbon Format and Chart consolidation — plan

Status: **plan only.** This document changes no Ribbon XML, C#, test, script or `docs/STATUS.md`.
It is the second increment of work item [`R5.27`](../docs/work-items/R5.27-ribbon-layout-reshape.md);
the first increment (group merges, split demotions, nested boxes) is implemented and staged, not
committed, and its live-Excel gate is still owed.

Brief being answered, verbatim: *"continue the previous review by reviewing the format and chart
groups to consolidate some of the current dropdowns and edit boxes into split buttons or drop down
menus, full changing of those layout shapes is permitted"*.

Reading of the brief used here: **permission to change shapes, not an obligation to**. The work
item's standing rule is that no command is removed or renamed (AC1,
[`R5.27:94`](../docs/work-items/R5.27-ribbon-layout-reshape.md:94)), and ADR-0056/ADR-0058 forbid
turning a recovery surface into a hidden one. A consolidation that fails either rule is a product
decision, not a layout edit.

Design record from increment 1, read and not edited:
[`plans/RIBBON-LAYOUT-RESHAPE-PLAN.md`](RIBBON-LAYOUT-RESHAPE-PLAN.md) (revision 2) and
[`plans/RIBBON-LAYOUT-RESHAPE-IMPLEMENTATION-REVIEW.md`](RIBBON-LAYOUT-RESHAPE-IMPLEMENTATION-REVIEW.md).

---

## 1. Outcome statement

The two groups hold **20 command-bearing controls** — 5 in Format (`grpLabels`) and 15 in Chart
(`grpPlotArea`) — plus the existing duration split container. All 21 were inventoried and tested
against two rules: *a split primary must act* and *a replacement must keep the current value
visible*. **Zero controls are recommended to change in this increment.** Nine rows are **KEEP**
(already the right shape), and **twelve proposed consolidations are REJECTED**, each by a named
failure rather than by taste.

The single most important rejection: **every proposed menu-row or split form for a `dropDown`
hides the current value.** A `dropDown` displays its selection while closed; a menu shows ticks or
pressed states only while open, and a split primary that does not project the value shows nothing.
Two of the six date-row controls (the `Auto` check boxes) are the same loss in a different shape:
their pressed state is the only visible signal of automatic date derivation, and a split container
cannot be gated correctly in both the auto-on and auto-off states (proof in §5.2).

The recommended set is therefore **capability-neutral because it is empty**. The evidence that no
consolidation also reduces width is in §4.2-§4.3: each affected group's width is set by the widest row
that must remain, so moving a control into a menu saves **0 px** in Format and **0 px** in Chart
unless the edit boxes themselves leave — which they cannot, because `editBox` is not a legal menu
child ([`MenuRegular`](https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.menuregular?view=openxml-3.0.1),
retrieved 2026-12-08).

Four product alternatives need the owner's decision (§10): a "Chart dates…" dialog, a "Custom
margin…" dialog, a cycling primary for Size or Time scale, and a "Row labels…" dialog; a fifth,
optional decision covers a contract guard. Each alternative either retires command ids (AC1) or
adds behaviour. **The recommendation for all five is No**, and the smallest diff is no layout edit.

---

## 2. Evidence ledger

### 2.1 Facts

| # | Fact | Source |
|---|---|---|
| F1 | Format is `grpLabels`, label `"Format"`, and contains `boxFormatColumn` (vertical: `btnChartTitle`, `btnThemeSettings`, `boxCustomStyle`) plus `boxDescriptionLabel` and `boxDateLabel`. | [`Ribbon.xml:148-172`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:148) |
| F2 | `boxCustomStyle` is horizontal and holds `lblCustomStyle` and `ddnCustomStyle`; `ddnCustomStyle` is a dynamic `dropDown` (`getItemCount`, `getItemID`, `getItemLabel`, `getSelectedItemIndex`, `onAction="OnCustomStyleChange"`). | [`Ribbon.xml:159-162`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:159) |
| F3 | `ddnDescriptionLabel` and `ddnDateLabel` are dynamic `dropDown`s with the same four item callbacks and `onAction` names `OnDescriptionLabelChange` / `OnDateLabelChange`. | [`Ribbon.xml:164-171`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:164) |
| F4 | Chart is `grpPlotArea`; `boxChartDates` (vertical) holds the Start row, the Finish row and the Scale row; `boxChartSize` (vertical) holds Size, Margin and the Width/Height measure row; `spbDurationMode` is last. | [`Ribbon.xml:182-266`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:182) |
| F5 | Each date row is exactly `labelControl`, `editBox`, icon-only `button` (`showLabel="false"`), `checkBox` labelled `Auto`; the edit box and picker share the `!auto` gate, the check box carries the shared chart gate. | [`Ribbon.xml:188-201`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:188) |
| F6 | `ddnPlotTimeScale` has 4 static items whose ids encode scale and month form (`Month-MM`, `Month-MMM`, `Quarter`, `Week`) and projects the current selection through `getSelectedItemIndex="GetTimeScale"`. | [`Ribbon.xml:204-209`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:204) |
| F7 | `ddnSize` has 5 static items (four presets plus `SizeCustom`) and projects through `getSelectedItemIndex="GetSize"`. | [`Ribbon.xml:224-230`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:224) |
| F8 | `ddnMargin` has 4 static items, projects through `getSelectedItemIndex="GetMargin"`, and is disabled while the size is Custom; `edtMarginCm` is enabled only when the margin is Custom and the size is not. | [`Ribbon.xml:232-242`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:232); [`GanttRibbon.Callbacks.cs:1413`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1413), [`:1435`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1435) |
| F9 | `edtSizeWidthCm` is the editable Custom width and a disabled live readout otherwise; the height is a `labelControl` fed by `getLabel="GetPlotHeightLabel"`. | [`Ribbon.xml:248-253`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:248); [`GanttRibbon.Callbacks.cs:1618`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1618) |
| F10 | The duration split is already a projecting primary: `getLabel="GetDurationModeLabel"`, click toggles the mode, and its menu holds two independent `toggleButton` rows plus the work-day dialog row. | [`Ribbon.xml:258-265`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:258) |
| F11 | The truth table gates the Format controls as follows: `btnChartTitle` and `btnThemeSettings` = workbook + initialised + Gantt sheet; `ddnCustomStyle` adds the single style-key row and at least one custom key; `ddnDescriptionLabel` adds exactly one body row; `ddnDateLabel` adds one body row with either vocabulary resolved. | [`RibbonState.cs:338-360`](../src/GanttCreator.AddIn/RibbonState.cs:338), [`:407-410`](../src/GanttCreator.AddIn/RibbonState.cs:407) |
| F12 | The truth table gates the Chart controls as follows: `ddnPlotTimeScale`, `ddnSize`, `ddnMargin`, the duration split and its rows = workbook + initialised + Gantt sheet; the two `Auto` boxes = the same; the date edit boxes and pickers = the same **and** `!auto`; `edtMarginCm` and `edtSizeWidthCm` are computed from the margin/size facts. | [`RibbonState.cs:375-406`](../src/GanttCreator.AddIn/RibbonState.cs:375); [`GanttRibbon.Callbacks.cs:1413`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1413), [`:1618`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1618) |
| F13 | `OnSizeChange` and `OnMarginChange` are three-argument handlers `(IRibbonControl, string selectedId, int selectedIndex)`; `OnSizeChange` already ignores `control.Id` and reads the selected item id. A two-argument overload was rejected by Excel live on 2026-11-13. | [`GanttRibbon.Callbacks.cs:1589`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1589), [`:1653`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1653), [`:1146`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1146) |
| F14 | `splitButton` is `CT_SplitButtonRegular`: a choice of at most one `button` **or** one `toggleButton`, then at most one `menu` of type `CT_MenuRegular`. `size` belongs to the split container (`CT_SplitButton` extends the regular type with `AG_SizeAttributes`). | [SplitButtonRegular](https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.splitbuttonregular?view=openxml-3.0.1), [SplitButton](https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.splitbutton?view=openxml-3.0.1), retrieved 2026-12-08 |
| F15 | `CT_MenuRegular` children are exactly `control`, `button`, `checkBox`, `gallery` (`CT_GalleryRegular`), `toggleButton`, `menuSeparator`, `splitButton` (`CT_SplitButtonRegular`), `menu`, `dynamicMenu`. `dropDown`, `editBox` and `comboBox` are absent. | [MenuRegular](https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.menuregular?view=openxml-3.0.1), retrieved 2026-12-08 |
| F16 | In this namespace the `dropDown` element is `CT_DropDownRegular`, whose attribute groups are `AG_Action`, `AG_Enabled`, `AG_Image` and `AG_DropDownAttributes` plus `getSelectedItemID`/`getSelectedItemIndex`/`showItemLabel`. There is **no `AG_SizeAttributes`**: `size` is not legal on a `dropDown`. This closes the increment-1 plan's open unknown U1 for `dropDown`. | [DropDownRegular](https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.dropdownregular?view=openxml-3.0.1); the `Box` child list names `dropDown: A CT_DropDownRegular` — [Box](https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.box?view=openxml-3.0.1), retrieved 2026-12-08 |
| F17 | A `box` may contain a `gallery` of type `CT_Gallery`, which does carry `size`; a `menu` may contain a `gallery` of type `CT_GalleryRegular`, which does not. `box` may contain `box` (`CT_Box`), re-confirming increment 1's F26. | [Box](https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.box?view=openxml-3.0.1), [Gallery](https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.gallery?view=openxml-3.0.1), [GalleryRegular](https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.galleryregular?view=openxml-3.0.1), retrieved 2026-12-08 |
| F18 | Gallery callbacks are `getItemCount(control)`, `getItemID(control, index)`, `getItemLabel(control, index)`, `getItemImage(control, index)`, `getSelectedItemIndex(control)` and `onAction(control, selectedId, selectedIndex)`. The `onAction` shape is identical to `dropDown`'s. | Microsoft, "Customizing the 2007 Office Fluent Ribbon for Developers (Part 3 of 3)", Table 4, [aa722523](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2007/aa722523%28v=office.12%29), retrieved 2026-12-08 |
| F19 | A `button` `onAction` is `(control)`; a `toggleButton` `onAction` is `(control, pressed)`; a `checkBox` `onAction` is `(control, pressed)`. Only `dropDown` and `gallery` use the three-argument form. | same Table 4 page as F18 |
| F20 | The contract tests pin 73 command ids, 46 distinct `onAction` names, 4 `onChange` names, an 83-entry gate map (73 commands + 10 split containers), 8 groups, 10 splits, no `dropDown`/`editBox`/`comboBox` inside any menu, and box parents of `group`/`box` only. | [`RibbonLayoutContractTests.cs:32`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:32), [`:117`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:117), [`:186`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:186), [`:423-492`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:423) |
| F21 | A separate ordered pin lists the 46 `getEnabled`-bearing commands grouped by element type (`button`, then `toggleButton`, then `dropDown`, then `menu`, then `editBox`), in document order. | [`GanttRibbonXmlTests.cs:377-532`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:377) |
| F22 | The staged document has 151 id-bearing elements and 74 keytips; the increment-1 review re-derived both. | [`RIBBON-LAYOUT-RESHAPE-IMPLEMENTATION-REVIEW.md:84-104`](RIBBON-LAYOUT-RESHAPE-IMPLEMENTATION-REVIEW.md:84) |
| F23 | Increment 1's plan already rejected "a split of `btnThemeSettings` + `btnChartTitle`" (different object classes, no obvious primary) and "a split of `ddnSize`/`ddnMargin`" (drop-downs cannot be menu children; a split primary must be a button). | [`RIBBON-LAYOUT-RESHAPE-PLAN.md:755-766`](RIBBON-LAYOUT-RESHAPE-PLAN.md:755) |
| F24 | Under increment 1's width model the Format group is 488 px and the Chart group is 524 px; Format's first column is 168 px because of the custom-style row, and Chart's size column is 240 px because of the margin row. | [`RIBBON-LAYOUT-RESHAPE-PLAN.md:915-923`](RIBBON-LAYOUT-RESHAPE-PLAN.md:915) |
| F25 | Menu toggle buttons are independent, not radio members: Excel reports "unpressed" on a click of the already-active row, and the duration handler has a documented repaint path for exactly that live defect. | [`GanttRibbonChartTests.cs:281-304`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:281) |
| F26 | A `menu` is a legal top-level control in a `box`/`group` and can carry `itemSize="large"`; it has no selected-item projection. | [`Menu`](https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.menu?view=openxml-3.0.1), retrieved 2026-12-08; F15 |

### 2.2 Inferences (stated as such)

| # | Inference | Why it matters |
|---|---|---|
| I1 | For a `dropDown`, changing a value costs two clicks (open, pick). A split menu row also costs two (arrow, row). The regression is therefore **not click count** but the loss of the closed-state value projection. | Prevents arguing a split is "one extra click" when it is not |
| I2 | The date-row split is gated wrongly in both possible forms. If the container takes the primary's `!auto` gate, the `Auto` row inside is unreachable while auto is on, so the user cannot switch it off. If the container takes the shared `W+S+G` gate, the arrow is live while the primary is disabled — the exact "live arrow beside a dead primary" defect the owner reported on 2026-12-02. | Makes the date-row split a hard rejection, not a preference |
| I3 | No Format/Chart consolidation can reduce width while the edit boxes and the custom-style row stay: a vertical box's width is its widest child, and the widest children are `boxCustomStyle` (168 px) in Format and `boxMargin` (240 px) in Chart. | The "more condensed" goal is not served by this increment |
| I4 | A gallery replacing `ddnSize` is callback-neutral (F18: same `onAction` arity; static `<item>` children keep the five ids) but consolidates nothing and introduces a control type this repository has never shipped. | It is the only schema-clean alternative, and it is still churn |
| I5 | A menu row conversion of any `dropDown` would import the independent-toggle defect (F25) and need a new radio-reconciliation behaviour. | Confirms such a conversion is a behaviour change, not a layout edit |
| I6 | `btnChartTitle` and `btnThemeSettings` are peer dialog commands, not variations of one command; neither is a default for the other. | Restates and confirms increment 1's §5.5 rejection |

### 2.3 Unknowns

| # | Unknown | Handling |
|---|---|---|
| U1 | How Excel renders a `gallery` in this add-in. None has ever shipped here. | Not proposed; if ever approved, a live-host gate is mandatory |
| U2 | Whether Excel re-queries menu `getEnabled`/`getPressed` each time a menu opens. | Still open from increment 1 (U5); no increment-2 design depends on it |
| U3 | Absolute pixel widths. The numbers here are increment 1's model, not a measurement. | The ratio/zero-delta argument is the claim; a measurement is an Office-gate item |
| U4 | Whether a top-level `menu` with large rows would render acceptably inside the Chart column. | Not proposed; no evidence exists either way |

No tool output is claimed beyond the reads and Microsoft pages cited above. **No build, test or gate
was run for this plan.** The increment-1 implementation's automated results remain the record in
[`R5.27`](../docs/work-items/R5.27-ribbon-layout-reshape.md:31); its Office gate is still owed.

---

## 3. Capability inventory

### 3.1 Format (`grpLabels`, label "Format")

| id | Element | `size` | Label / caption | Callbacks | Gate | What the user can do |
|---|---|---|---|---|---|---|
| `btnChartTitle` | `button` | normal | Chart title... | `getImage=GetGlyph`, `onAction=OnChartTitleClick` | `GetEnabled` → workbook + initialised + Gantt sheet | Open the title dialog; set or clear the chart-wide title |
| `btnThemeSettings` | `button` | normal | Theme settings... | `getImage=GetGlyph`, `onAction=OnThemeSettingsClick` | `GetEnabled` → same | Open the theme dialog; edit entity styles, chrome and custom styles |
| `ddnCustomStyle` | `dropDown` | normal | (captioned by `lblCustomStyle` "Custom style:") | `getItemCount=GetCustomStyleCount`, `getItemID=GetCustomStyleItemID`, `getItemLabel=GetCustomStyleItemLabel`, `getSelectedItemIndex=GetCustomStyleSelectedIndex`, `onAction=OnCustomStyleChange` | `GetEnabled` → same + one style-key row + at least one custom style | Pick the custom style applied to the selected Custom Activity / Custom Milestone row; the list is projected per row and the current style is displayed |
| `ddnDescriptionLabel` | `dropDown` | normal | (captioned by `lblDescriptionLabel` "Description") | `getItemCount=GetDescriptionLabelCount`, `getItemID=GetDescriptionLabelItemID`, `getItemLabel=GetDescriptionLabelItemLabel`, `getSelectedItemIndex=GetDescriptionLabelSelectedIndex`, `onAction=OnDescriptionLabelChange` | `GetEnabled` → same + exactly one body row | Choose the selected row's description-label position, from the positions its type permits; the current choice is displayed |
| `ddnDateLabel` | `dropDown` | normal | (captioned by `lblDateLabel` "Date") | `getItemCount=GetDateLabelCount`, `getItemID=GetDateLabelItemID`, `getItemLabel=GetDateLabelItemLabel`, `getSelectedItemIndex=GetDateLabelSelectedIndex`, `onAction=OnDateLabelChange` | `GetEnabled` → same + one body row with either date vocabulary or delineator placement resolved | Choose which date label the selected row shows, or a delineator corner; the current choice is displayed |

Captions `lblCustomStyle`, `lblDescriptionLabel` and `lblDateLabel`, and the containers
`boxFormatColumn`, `boxCustomStyle`, `boxDescriptionLabel`, `boxDateLabel`, are layout, not
commands.

### 3.2 Chart (`grpPlotArea`)

| id | Element | `size` | Label / caption | Callbacks | Gate | What the user can do |
|---|---|---|---|---|---|---|
| `edtPlotStartDate` | `editBox` | normal (no `size` attribute exists) | (captioned by `lblPlotStartDate` "Start") | `getText=GetPlotStartDate`, `onChange=OnPlotStartDateChange`, `sizeString=dd-mmm-yy` | `GetPlotStartDateEnabled` → shared + `!PlotStartAuto` | Type an explicit chart start date; disabled while Auto is on |
| `btnPlotStartCalendar` | `button` | normal | Start date, `showLabel="false"` | `getImage=GetGlyph`, `onAction=OnPlotStartCalendarClick` | `GetEnabled` → shared + `!PlotStartAuto` | Open a calendar and pick the chart start date; disabled while Auto is on |
| `chkPlotStartAuto` | `checkBox` | normal | Auto | `getPressed=GetPlotStartAuto`, `onAction=OnPlotStartAutoClick` | `GetEnabled` → shared | Turn derived-from-data start on or off; its pressed state is the visible signal |
| `edtPlotFinishDate` | `editBox` | normal | (captioned by `lblPlotFinishDate` "Finish") | `getText=GetPlotFinishDate`, `onChange=OnPlotFinishDateChange`, `sizeString=dd-mmm-yy` | `GetPlotFinishDateEnabled` → shared + `!PlotFinishAuto` | Type an explicit chart finish date; disabled while Auto is on |
| `btnPlotFinishCalendar` | `button` | normal | Finish date, `showLabel="false"` | `getImage=GetGlyph`, `onAction=OnPlotFinishCalendarClick` | `GetEnabled` → shared + `!PlotFinishAuto` | Open a calendar and pick the chart finish date; disabled while Auto is on |
| `chkPlotFinishAuto` | `checkBox` | normal | Auto | `getPressed=GetPlotFinishAuto`, `onAction=OnPlotFinishAutoClick` | `GetEnabled` → shared | Turn derived-from-data finish on or off; its pressed state is the visible signal |
| `ddnPlotTimeScale` | `dropDown` | normal | (captioned by `lblPlotTimeScale` "Scale") | `getSelectedItemIndex=GetTimeScale`, `onAction=OnTimeScaleChange`; 4 static items | `GetEnabled` → shared | Choose Month (MM), Month (MMM), Quarter or Week; commits scale and label form together; the current scale is displayed |
| `ddnSize` | `dropDown` | normal | (captioned by `lblSize` "Size") | `getSelectedItemIndex=GetSize`, `onAction=OnSizeChange`; 5 static items | `GetEnabled` → shared | Choose a page/slide preset or Custom; the current preset is displayed; Custom switches the width box to editable |
| `ddnMargin` | `dropDown` | normal | (captioned by `lblMargin` "Margin") | `getSelectedItemIndex=GetMargin`, `onAction=OnMarginChange`; 4 static items | `GetMarginEnabled` → shared and not Custom size | Choose Narrow/Normal/Wide/Custom; the current margin is displayed; Custom enables the centimetre box |
| `edtMarginCm` | `editBox` | normal | (unit `lblMarginUnit` "cm") | `getText=GetMarginCm`, `onChange=OnMarginCmChange`, `sizeString=0.00` | `GetMarginCmEnabled` → shared and margin Custom and not Custom size | Type the custom margin in centimetres |
| `edtSizeWidthCm` | `editBox` | normal | (unit `lblSizeWidthUnit` "cm") | `getText=GetSizeWidthCm`, `onChange=OnSizeWidthCmChange`, `sizeString=00.00` | `GetSizeWidthCmEnabled` → shared and Custom size | Type the Custom chart width; with a preset it is a disabled live width readout |
| `btnDurationMode` | `button` (split primary) | inherits large | `getLabel=GetDurationModeLabel` | `getImage=GetGlyph`, `onAction=OnDurationModePrimaryClick` | `GetEnabled` → shared | Shows the current duration mode and toggles it |
| `btnDurationCalendar` | `toggleButton` | menu row | Calendar days (n c/d) | `getPressed=GetDurationCalendarPressed`, `onAction=OnDurationModeClick` | `GetEnabled` → shared | Select calendar-day duration; pressed shows the active mode |
| `btnDurationWorking` | `toggleButton` | menu row | Working days (n w/d) | `getPressed=GetDurationWorkingPressed`, `onAction=OnDurationModeClick` | `GetEnabled` → shared | Select working-day duration; pressed shows the active mode |
| `btnWorkDaySettings` | `button` | menu row | Work day settings... | `onAction=OnWorkdaySettingsClick` | `GetEnabled` → shared | Open the workbook working-calendar editor |
| `spbDurationMode` | `splitButton` | large | — | — | `GetEnabled` → shared | Container for the four rows above; primary projects and acts |

The `lblPlotStartDate`/`lblPlotFinishDate`/`lblPlotTimeScale`/`lblSize`/`lblMargin`/
`lblMarginUnit`/`lblSizeWidth`/`lblSizeWidthUnit` captions and `lblPlotHeight` (label fed by
`getLabel=GetPlotHeightLabel`) are layout/readout, not commands. `boxChartDates`, `boxPlotStart`,
`boxPlotFinish`, `boxPlotTimeScale`, `boxChartSize`, `boxSizePreset`, `boxMargin` and
`boxPlotDimensions` are containers.

### 3.3 Click-cost vocabulary used in §4

| Shape | Cost to invoke its command or change its value | Current value visible while closed? |
|---|---|---|
| `dropDown` | 2 clicks (open, pick) | **Yes** — the control displays its selection |
| `checkBox` | 1 click | **Yes** — tick state |
| `editBox` | focus, type, commit | **Yes** — the text |
| dialog `button` | 1 click | n/a (command, not a value) |
| split primary | 1 click | Yes, if it projects via `getLabel`/`getPressed` |
| split menu row | 2 clicks (arrow, row) | **No** — only while the menu is open |
| top-level `menu` row | 2 clicks (menu, row) | **No** — only while the menu is open |

---

## 4. Verdict table and recommended shapes

### 4.1 The two tests applied

1. **Primary must act.** A split primary must do something other than open its own menu. A primary
   that only opens the menu is the ambiguous shape increment 1 rejected for Diagnostics
   ([`RIBBON-LAYOUT-RESHAPE-PLAN.md:755-766`](RIBBON-LAYOUT-RESHAPE-PLAN.md:755)).
2. **Current value must stay visible.** A `dropDown` displays its selection. A replacement that
   shows the value only while a menu is open, or not at all, is a capability loss even when every
   item is still reachable.

A third test, taken from the work item, applies to every row: **no command id may disappear**
(AC1, [`R5.27:94`](../docs/work-items/R5.27-ribbon-layout-reshape.md:94)).

### 4.2 Verdict table (one row per command control, plus the duration container)

| Control | Current shape | Verdict | If changed: new shape, owner of the primary action, menu children | Capability preserved? | Clicks before → after | Width change |
|---|---|---|---|---|---|---|
| `btnChartTitle` | normal `button`, one-click dialog | **REJECT** — pairing with Theme settings gives neither command a defensible primary (F23/I6); one dialog would be invisible behind the other's arrow for 0 px saved | Split with `btnThemeSettings` as either primary; no menu child is a variation of the other | Yes only if nothing moves; as a split, one command becomes hidden until the arrow opens | 1 → 2 for the hidden command | **0** — `boxFormatColumn` is 168 px from `boxCustomStyle`, so removing this button does not narrow it |
| `btnThemeSettings` | normal `button`, one-click dialog | **REJECT** — same pairing; "Theme settings" does not cover the chart title, so a projecting primary would misname the menu | Split with `btnChartTitle`; the other dialog becomes the menu row | as above | 1 → 2 for the hidden command | **0** |
| `ddnCustomStyle` | dynamic `dropDown`, current style displayed | **REJECT** — the list is projected per selected row, so it cannot become static menu rows without duplicating the projection; a menu has no selected-item display; no primary action exists (assigning the already-assigned style is a no-op) | No viable split or menu form without a new dynamic-menu mechanism and a new primary action | **No** — the current style and the per-row list become invisible when closed | 2 → 2 to change (or 2 → n/a if dynamic rows are lost) | **0** |
| `ddnDescriptionLabel` | dynamic `dropDown`, current position displayed | **REJECT** — same dynamic-projection and selected-item objections; the allowed list is narrowed by the row's type | No viable form | **No** — the current position disappears from the closed ribbon | 2 → 2 | **0** |
| `ddnDateLabel` | dynamic `dropDown`, current choice displayed | **REJECT** — two vocabularies are projected per row (which-date or delineator corner); static rows would duplicate catalogue logic; no primary action | No viable form | **No** — the current choice disappears from the closed ribbon | 2 → 2 | **0** |
| `edtPlotStartDate` | `editBox`, typed date | **KEEP** — `editBox` can be neither a split primary nor a menu child (F15) | — | Yes | unchanged | 0 |
| `btnPlotStartCalendar` | icon-only `button`, opens a picker | **REJECT** — a split with `chkPlotStartAuto` has no correct container gate (I2): `!auto` makes Auto unreachable while checked, `W+S+G` leaves the arrow live beside a disabled primary; the picker would also grow from 24 px to a large control | Split primary = calendar, menu child = `chkPlotStartAuto` | **No** in at least one state | 1 → 1 (picker) but Auto 1 → 2 and hidden | **+40 to +48** in the dates column |
| `chkPlotStartAuto` | `checkBox`, visible tick | **REJECT** — its pressed state is the only visible signal that dates are derived; inside a closed menu it is invisible, and the gate trap above can make it unreachable | Menu row of the calendar split, or a `toggleButton` primary | **No** — the auto state disappears from the default surface | 1 → 2 | 0 alone; the split costs +40 to +48 |
| `edtPlotFinishDate` | `editBox`, typed date | **KEEP** — same schema constraint | — | Yes | unchanged | 0 |
| `btnPlotFinishCalendar` | icon-only `button`, opens a picker | **REJECT** — identical gate trap and discoverability loss to the Start row | Split primary = calendar, menu child = `chkPlotFinishAuto` | **No** in at least one state | 1 → 1 (picker) but Auto 1 → 2 and hidden | **+40 to +48** (already counted once for the dates column) |
| `chkPlotFinishAuto` | `checkBox`, visible tick | **REJECT** — identical to the Start Auto box | Menu row or `toggleButton` primary | **No** | 1 → 2 | 0 alone |
| `ddnPlotTimeScale` | 4-item `dropDown`, current scale displayed | **REJECT** — no primary action exists; a cycling primary is a new behaviour and unpredictable across four states; the month form is encoded in the item ids, so menu rows would need the same encoding with no projection | Split with a cycling primary or static rows; owner would be a new callback | **No** — the current scale/label form disappears from the closed ribbon | 2 → 2 (rows) or 1 (cycle, new behaviour) | **0** — the dates column is 200 px from the start/finish rows |
| `ddnSize` | 5-item `dropDown`, current preset displayed | **REJECT** — no primary action; cycling is a new behaviour; a gallery is schema-legal but is a one-for-one replacement with no consolidation and no shipped precedent (I4) | (a) split with a projecting cycling primary and 5 toggle rows; (b) gallery inside the split menu; (c) keep | **No** for (a)/(b) unless the primary projects the preset, and (b) cannot take `size` as a menu child (F17) | 2 → 2 (rows) or 1 (cycle, new behaviour) | **0** — the size column is 240 px from the margin row |
| `ddnMargin` | 4-item `dropDown` + `edtMarginCm` + unit | **REJECT** — no primary action; a menu cannot hold the edit box Custom needs (F15), so the row cannot shrink; menu rows would hide the current margin | Split with a new "Custom margin…" primary and Narrow/Normal/Wide rows; edit box stays outside | **No** — the current margin disappears; Custom still depends on the outside box | 2 → 2 (rows) or 1 + dialog (new command) | **0** while the edit box stays; ≈ −156 only if a dialog also replaces the edit box (retires 2 ids) |
| `edtMarginCm` | `editBox`, typed centimetres | **KEEP** — cannot be a menu child or a split primary; Custom requires a typed value | — | Yes | unchanged | 0 |
| `edtSizeWidthCm` | `editBox`, typed Custom width / disabled readout | **KEEP** — same schema constraint; also the preset's live width readout | — | Yes | unchanged | 0 |
| `btnDurationMode` | split primary, projects the mode, click toggles | **KEEP** — this is the precedent the whole review measures against, not a candidate | — | Yes | 1 | 0 |
| `btnDurationCalendar` | menu `toggleButton`, pressed state | **KEEP** — already a menu row inside the one split that has a real primary action | — | Yes | 2 | 0 |
| `btnDurationWorking` | menu `toggleButton`, pressed state | **KEEP** — same | — | Yes | 2 | 0 |
| `btnWorkDaySettings` | menu `button`, dialog | **KEEP** — a secondary dialog under the command it configures | — | Yes | 2 | 0 |
| `spbDurationMode` | large `splitButton` | **KEEP** — already the right shape; changing it would add churn and risk the F25 radio reconciliation | — | Yes | — | 0 |

**Counts: 0 changed, 9 KEEP, 12 REJECT.**

### 4.3 Recommended lossless consolidations

**None.** The recommended change set is empty. Every candidate that keeps every capability also
keeps every control's current-value display, and no candidate that changes a shape meets both tests:

- the three dynamic drop-downs cannot be static rows without losing a per-row projection;
- the six date-row controls have no gate-correct split form;
- the three static drop-downs have no primary action to be the split's acting half;
- the two dialog buttons are peers, not variations;
- the duration split is already the model.

Because each affected group's width is set by its widest remaining row (F24/I3), none of the
rejected forms saves width either. The smallest coherent diff for this increment is **no layout
edit**.

### 4.4 Conditional shapes (only if an owner decision in §10 says yes)

These are **not recommendations**; they are the annotated forms a decision would unlock. None is
implemented by this plan.

**C1 — `ddnSize` as a `gallery` (callback-neutral, no consolidation).** Schema-legal in a `box`
(F17); the five ids stay `item` ids; `OnSizeChange`/`GetSize` work unchanged because a gallery
`onAction` has the drop-down's three-argument shape (F18/F19). The same is true of `OnMarginChange`
if a margin gallery were ever proposed. Neither handler can serve a `button` row (one argument) or
a `toggleButton` row (two arguments) (F19), which is why every menu-row form in this review needs
new callbacks. C1 replaces one control with one control and introduces an unshipped control type,
so it is rejected as churn — but it is the only shape change that needs **no new callback**.

```xml
<!-- C1: NOT RECOMMENDED. Element name change only; every id and callback is retained.
     Gallery is CT_Gallery in a box and may take size; this one stays normal like the dropDown. -->
<gallery id="ddnSize" keytip="SZ" screentip="Output size"
         supertip="Chooses the page or slide size the chart is generated for, or Custom to type the width in centimetres. The current size is shown."
         getSelectedItemIndex="GetSize" getEnabled="GetEnabled" onAction="OnSizeChange"
         columns="1" showItemLabel="true">
  <item id="A4Portrait" label="A4 (portrait)"/>
  <item id="A4Landscape" label="A4 (landscape)"/>
  <item id="Presentation16x9" label="Presentation 16:9"/>
  <item id="Presentation4x3" label="Presentation 4:3"/>
  <item id="SizeCustom" label="Custom"/>
</gallery>
```

**C2 — `ddnSize` as a split with a cycling primary (new behaviour, new callbacks).** The primary
would project the current preset and advance to the next on click; the menu would hold the five
picks. A `button` row's `onAction` is one-argument and a `toggleButton` row's is two-argument
(F19), so the existing three-argument `OnSizeChange` **cannot** serve either; new row and cycle
callbacks are required, and the five ids move from `item` to row elements.

```xml
<!-- C2: NEEDS A DECISION. New ids: spbSize, mnuSize, btnSizeCycle. New callbacks:
     GetSizeLabel (projects the current preset), OnSizeCycle, OnSizeRowClick (1-arg).
     The primary is the only place the current preset stays visible. -->
<splitButton id="spbSize" size="large" getEnabled="GetEnabled">
  <button id="btnSizeCycle" getLabel="GetSizeLabel" getImage="GetGlyph" keytip="SZ"
          screentip="Output size" supertip="Shows the current preset. Click to advance; open the list to pick one."
          getEnabled="GetEnabled" onAction="OnSizeCycle"/>
  <menu id="mnuSize">
    <button id="A4Portrait" label="A4 (portrait)" onAction="OnSizeRowClick"/>
    <button id="A4Landscape" label="A4 (landscape)" onAction="OnSizeRowClick"/>
    <button id="Presentation16x9" label="Presentation 16:9" onAction="OnSizeRowClick"/>
    <button id="Presentation4x3" label="Presentation 4:3" onAction="OnSizeRowClick"/>
    <button id="SizeCustom" label="Custom" onAction="OnSizeRowClick"/>
  </menu>
</splitButton>
```

**C3 — a "Chart dates…" dialog.** One large `button id="btnChartDates"` would replace
`edtPlotStartDate`, `btnPlotStartCalendar`, `chkPlotStartAuto`, `edtPlotFinishDate`,
`btnPlotFinishCalendar` and `chkPlotFinishAuto`. It would consolidate six controls into one and
save ≈ 120 px of the dates column, but it **retires six command ids** (AC1), removes the
at-a-glance Auto state, and adds a dialog the repository does not have. Owner decision D2-1.

**C4 — a "Custom margin…" dialog.** One `button id="btnMarginSettings"` would replace `ddnMargin`
and `edtMarginCm` (and the `cm` caption), saving ≈ 156 px on the widest Chart row. It retires two
command ids and needs a dialog. Owner decision D2-2.

**C5 — a "Row labels…" dialog.** One `button id="btnRowLabels"` would replace `ddnCustomStyle`,
`ddnDescriptionLabel` and `ddnDateLabel`. It must reproduce three dynamic per-row lists inside the
dialog and retires three command ids. Owner decision D2-4.

---

## 5. Preservation proof

### 5.1 Accepted changes

None, so there is no before/after path to prove. The retention baseline is therefore the increment-1
contract unchanged: 73 command ids, 46 `onAction`, 4 `onChange`, 83 gate entries, 10 splits, 151
id-bearing elements, 74 keytips (F20-F22).

### 5.2 Rejected changes — the capability each would lose

| Candidate | Capability or state lost | Proof |
|---|---|---|
| Chart title + Theme settings as one split | One of two one-click dialog commands becomes invisible until the arrow opens | Neither command is a variation of the other (F23/I6); the closed primary names only one |
| Custom style / description / date label as menu rows | The row's **current** style, description position or date choice ceases to be displayed while the menu is closed; the per-row item projection must be duplicated or a `dynamicMenu` mechanism introduced | F2/F3 (per-row callbacks), F15 (menus have no selected-item display), I1 |
| Date rows as a calendar-primary split | The `Auto` tick stops being visible, and the split's gate cannot satisfy both states: `!auto` on the container makes Auto unreachable while auto is on; `W+S+G` leaves a live arrow beside a disabled primary | F5, F11/F12, I2 |
| Time scale as a split | The current scale **and** month label form stop being displayed; the primary would need a new cycle behaviour across four states | F6, F10 (only a projecting primary preserves a value), I5 |
| Size as a split (cycle) | The current preset stops being displayed unless a new projecting label callback is written; the primary's cycle is new behaviour | F7, C2 |
| Size as a gallery | Nothing is lost (value still projects) but nothing is gained: one control replaces one control and `gallery` has never shipped here | F17, F18, I4 |
| Margin as a split | The current margin stops being displayed; the `Custom` mode still needs the outside edit box, so the row cannot shrink; menu toggle rows import the independent-toggle defect | F8, F15, F25 |
| A top-level `menu` holding any of these rows | Same projection loss as the split-menu form, with no acting primary at all | F26 |

### 5.3 Click-path proof, before → after

| Interaction | Today | If the rejected form shipped |
|---|---|---|
| Choose a time scale / size / margin | 2 clicks; value always visible | 2 clicks (arrow + row); value hidden while closed |
| Toggle Auto start/finish | 1 click; tick visible | 2 clicks; state hidden — and possibly unreachable while auto is on |
| Open Chart title / Theme settings | 1 click each | 1 click for the primary, 2 for the hidden peer |
| Type a start/finish date or margin/width | Focus, type, commit | Unchanged — `editBox` cannot move |
| Toggle duration mode | 1 click on a projecting primary | Unchanged (KEEP) |

---

## 6. Gate, `RibbonState` and contract impact

### 6.1 The recommended set (no change)

| Area | Impact |
|---|---|
| Command ids | All 73 survive; none renamed (AC1) |
| Menu rows | None added or removed |
| `RibbonState.IsEnabled` | Learns nothing; every arm is unchanged |
| `RibbonState.IsVisible` | Unchanged; both groups keep `Mode != FirstRun` |
| Gate map | 83 entries unchanged (73 commands + 10 splits) |
| Split shape | 10 splits unchanged |
| Id-bearing elements / keytips | 151 / 74 unchanged |
| `RibbonControlIds` | No constant added, removed or renamed |
| Ordered gated pin | 46 entries unchanged, including the increment-1 reorder of `ddnCustomStyle` |

### 6.2 Conditional deltas, if a decision is later approved

| Conditional | Ids added / retired | `RibbonState.IsEnabled` must learn | Pins that move |
|---|---|---|---|
| C1 Size gallery | None; `ddnSize` keeps its id but changes element type | Nothing | `RibbonLayoutContractTests.CommandElements` must add `gallery` or the 73-id retention silently drops one; `GanttRibbonXmlTests`'s gated query must add `gallery`; `RibbonCallbackSignatureTests` needs `gallery` rules for `getSelectedItemIndex` and `onAction`; `RibbonDropdownContractTests.ItemIds` reads `dropDown` descendants, so `Every_size_item_id_lands_on_its_own_index` fails until it reads the gallery's items; the chart test's `dropDown` list changes |
| C2 Size split | Adds `spbSize`, `mnuSize`, `btnSizeCycle`; five item ids become row ids; `ddnSize` disappears | Container and primary arms on the same `W+S+G` predicate; row callbacks are new | Split count 10 → 11; gate map +3; 73-id baseline rewritten; ordered gated pin rewritten; `GetSize` replaced by `GetSizeLabel`; `RibbonDropdownContractTests.Every_size_item_id_lands_on_its_own_index` must read row ids instead of dropDown items; the size-column facts in `GanttRibbonChartTests` move |
| C3 Chart dates dialog | Adds `btnChartDates`; retires six ids | One new arm on the shared predicate | 73-id baseline shrinks; gate map shrinks; ordered pin rewritten; `GanttRibbonChartTests` date-row facts replaced |
| C4 Margin dialog | Adds `btnMarginSettings`; retires `ddnMargin`, `edtMarginCm` | One new arm; `GetMarginEnabled`/`GetMarginCmEnabled` retire | As C3 for the margin facts |
| C5 Row labels dialog | Adds `btnRowLabels`; retires three ids | One new arm on the shared predicate plus the selection facts | As C3 for the three Format facts |

Any of C2-C5 also changes `RibbonControlIds`, the gate map and the command-id baseline **in the
same commit**, and requires a new work item because it removes commands or adds behaviour, which
AC1 and this increment's exclusions forbid.

---

## 7. Test plan

### 7.1 Retention set that must remain byte-identical

For the recommended zero-change set, these are the assertions that must stay green **without
editing a test**:

| Assertion | Expected |
|---|---|
| `Every_command_keeps_its_id` | 73 ids, empty difference |
| `Every_callback_name_is_retained_and_resolves` | 46 `onAction`, 4 `onChange`, all resolvable |
| `Every_control_and_split_container_keeps_its_gate_attribute` | 83 `id|gate` entries |
| `The_tab_declares_the_eight_reshaped_groups` | 8 group ids |
| `Every_split_button_is_one_primary_plus_one_non_empty_menu` | 10 splits, each one `button` + one non-empty `menu`, `size="large"` |
| `No_dropdown_editbox_or_combobox_sits_inside_a_menu` | empty |
| `Every_box_is_a_group_child_or_a_box_child` | every box parent is `group` or `box` |
| `Ribbon_declares_getEnabled_on_exactly_the_gated_controls` | the same 46-entry ordered list |
| `Ribbon_ids_are_unique_across_the_whole_tab` | empty |
| `RibbonCallbackSignatureTests` (per element/attribute arity) | unchanged |
| `RibbonDropdownContractTests` (every margin, time-scale and size item id lands on its own index) | unchanged |

### 7.2 Gate map

No entry may be added, removed or re-valued. The two date edit boxes keep their computed getters;
the two calendar buttons keep the shared attribute; the two `Auto` boxes keep the shared gate; the
three static drop-downs and the margin pair keep their current getters. If a change is ever
proposed, the gate map is the first assertion that must change **in the same commit**, and the
container arm must match its primary (the increment-1 `spbCopySend` precedent).

### 7.3 Optional guard pin (owner decision D2-5)

If the owner wants the rejected shapes enforced rather than merely recorded, one fact is enough:

```text
No_split_wraps_a_check_box_or_a_gallery
  - assert no splitButton has a checkBox descendant;
  - assert no gallery element exists in the document.
Positive controls:
  - move chkPlotStartAuto into mnuDurationMode and assert the pin names chkPlotStartAuto;
  - rename ddnSize to gallery and assert the pin names gallery.
```

Recommendation: **do not add it.** No code change in this increment can introduce either shape, and
the existing menu-legality pin already covers the `dropDown`/`editBox` case. The review record is
the guard until someone proposes the shape again; at that point the pin ships with the proposal.
If the owner prefers enforcement now, the fact ships with its two mutation controls in the same
commit (F20's style).

### 7.4 Commands

```powershell
# If any test or XML change is approved later:
dotnet test tests/GanttCreator.AddIn.Tests --filter FullyQualifiedName~RibbonLayoutContractTests
pwsh -NoProfile -File scripts/verify-quick.ps1
pwsh -NoProfile -File scripts/verify.ps1          # clean tree, after the last commit
pwsh -NoProfile -File scripts/verify-office.ps1   # only for a shape actually shipped
```

**Not run for this plan** — it changes no code. The increment-1 Office gate remains owed and is not
discharged here.

---

## 8. Ordered implementation steps

Each step leaves a valid, loadable document. Because the recommendation is no layout change, the
only possible committed work is the optional guard and the documentation record.

| Step | Change | State after the step | Gate |
|---|---|---|---|
| 0 | Record this review in the work item and keep the plan as the design record. | No code changed; R5.27 remains the single in-progress item. | `check-md-links.ps1` |
| 1 | **Only if D2-5 is approved:** add `No_split_wraps_a_check_box_or_a_gallery` with its two mutation controls. | The XML is untouched and still loads; the new fact passes against it. | `dotnet test …~RibbonLayoutContractTests`; `verify-quick.ps1` |
| 2 | **Only if a C-series decision is later approved:** raise a new work item, because it retires ids or adds behaviour; do not ride it inside R5.27. | R5.27 closes without a layout change; the new item owns the change. | — |
| 3 | Doc pass: `docs/STATUS.md` records that increment 2 recommended no change; `docs/REPO-MAP.md`/`docs/02-ARCHITECTURE.md` need no edit because the surface did not move. | Docs and surface agree. | `check-status.ps1`, `check-md-links.ps1` |
| 4 | Branch-final gates when the increment is closed. | Clean tree; every gate observed or reported `Not run` with a reason. | `verify.ps1`; increment-1 `verify-office.ps1` still owed |

Step 2 is deliberately a **new work item**, not a step in this one: C2-C5 either remove command ids
or add a dialog/behaviour, and the work item's scope forbids both.

---

## 9. Risks

| # | Risk | Mitigation |
|---|---|---|
| R1 | A zero-change review is read as "no work done" | The verdict table names the failed test per candidate and the 0 px width result; the four decisions record what would unlock a change |
| R2 | A later implementer attempts the date-row split and ships the gate trap | I2 is recorded in the verdict table and in the work-item append; the optional guard (D2-5) can enforce it |
| R3 | A gallery is schema-legal but unshipped; its live render is unknown | C1 is marked not recommended; any future use needs the Office gate first (U1) |
| R4 | A menu-row conversion imports the independent-toggle defect already seen on duration | F25/I5; such a change needs radio reconciliation and is behaviour, not layout |
| R5 | The increment-1 nested-box load is still unproven | Not affected by this plan; the increment-1 Office gate remains owed |
| R6 | The width numbers are a model, not a measurement | Only the **zero-delta** argument is claimed; absolute widths remain an Office-gate item (U3) |
| R7 | A future owner approves C3-C5 and treats the dialog as a layout edit | Work item rules: a new command or a retired id needs its own item and AC1 authorisation |

---

## 10. Decisions required from the owner

Each decision is a product call, not a layout edit. **The recommendation for all five is No**, which
keeps the increment capability-neutral.

| # | Decision | Options and cost | Recommendation |
|---|---|---|---|
| **D2-1** | May a "Chart dates…" dialog replace the two date edit boxes, two calendar pickers and two `Auto` boxes? | (a) No — keep the six controls. (b) Yes — consolidates six into one and saves ≈ 120 px, but retires six command ids (AC1), hides the Auto state, and needs a new dialog. | **(a) No** |
| **D2-2** | May a "Custom margin…" dialog replace `ddnMargin` + `edtMarginCm`? | (a) No. (b) Yes — saves ≈ 156 px on the widest Chart row, but retires two ids and needs a dialog; the current margin must be projected in the button label. | **(a) No** |
| **D2-3** | May Size or Time scale gain a **cycling primary** (split with a projecting label and menu rows)? | (a) No — keep the drop-down with its always-visible current value. (b) Yes — one-click advance, but the cycle is new behaviour, the primary must project the value through a new callback, and menu rows need new 1-/2-argument callbacks because `OnSizeChange`/`OnTimeScaleChange` are 3-argument. | **(a) No** |
| **D2-4** | May a "Row labels…" dialog replace `ddnCustomStyle`, `ddnDescriptionLabel` and `ddnDateLabel`? | (a) No. (b) Yes — three dynamic per-row lists inside one dialog, retiring three ids; the dialog must reproduce each type's projection and the per-row gating. | **(a) No** |
| **D2-5** | Should the rejected shapes be enforced now by a contract pin? | (a) No — the review record is the guard; the XML cannot gain the shape without an edit. (b) Yes — one fact plus two mutation controls (test-only diff). | **(a) No**, unless the owner wants enforcement before the next layout attempt |

---

## 11. Out of scope

- Any new command id, dialog, callback, option, setting, glyph, palette or localisation.
- Retiring or renaming any command id (AC1) — including the ids a C-series dialog would replace.
- Any change to `RibbonState.IsEnabled` / `IsVisible` semantics or any `getEnabled` value.
- Any change to the duration split, its projected label or its menu.
- Any change to labels, keytips, screentips or supertips.
- The Data, Outline, Sheet, Export and Diagnostics groups.
- Column order, worksheet schema, scene, rendering, export fidelity or PowerPoint transfer.
- The increment-1 live-Excel gate; it remains owed and is not replaced by this review.
- `docs/STATUS.md` (forbidden by this task; the implementer updates it when the increment closes).

---

## Appendix — verification performed for this plan

Read-only: the work item, increment-1 plan and implementation review, `Ribbon.xml`,
`RibbonState.cs`, `RibbonControlIds.cs`, `GanttRibbon.Callbacks.cs`, the four ribbon test files,
`docs/00-PONYTAIL.md`, `docs/02-ARCHITECTURE.md`, ADR-0056, ADR-0058 and ADR-0078, and the Microsoft
Learn pages cited in §2.1. No build, test, script or Office host was run.
