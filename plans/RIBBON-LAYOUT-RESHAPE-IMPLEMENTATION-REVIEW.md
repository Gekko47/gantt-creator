# R5.27 ribbon layout reshape — implementation review

Reviewer mode: code-review. Date: 2026-12-08. Target: the staged (not committed) working tree.
Source of truth used: [`AGENTS.md`](../AGENTS.md), [`docs/02-ARCHITECTURE.md`](../docs/02-ARCHITECTURE.md),
[`docs/work-items/R5.27-ribbon-layout-reshape.md`](../docs/work-items/R5.27-ribbon-layout-reshape.md),
[`plans/RIBBON-LAYOUT-RESHAPE-PLAN.md`](../plans/RIBBON-LAYOUT-RESHAPE-PLAN.md) (revision 2, §5, §6, §8, §9),
[`plans/RIBBON-LAYOUT-RESHAPE-PLAN-REVIEW.md`](../plans/RIBBON-LAYOUT-RESHAPE-PLAN-REVIEW.md).

Scope: the 14 staged paths (`git diff --cached --stat`), with `HEAD` read through `git show HEAD:<path>`.
Out of scope: no live Excel host was available, so nothing here proves load, rendering or width.

---

## 1. Verdict

**Request changes.**

The implementation is sound. The "no functionality removed" proof holds against `HEAD`: I independently
rebuilt the command-id, `onAction`, `onChange`, gate-map, keytip and layout-container sets from
`HEAD`'s document and from the staged document, and every set reconciles exactly. The nested-box
structure is the plan's design, the new container gate is correct, and the four edited tests are
equivalent-or-stronger.

The requested changes are **documentation only**. Two shipped sentences are false, and one of them is
in the canonical architecture doc. Nothing in `src/` or `tests/` needs to change to clear this review.

- Blocking: **2**
- Non-blocking: **9**
- Tests weakened: **0** (one test drops a narrow ancillary assertion — non-blocking, listed)

---

## 2. Pre-change → post-change reconciliation

Method: both documents were parsed as XML with `local-name()`-based selection (the root carries the
Office 2009/07 namespace, so a bare `//button` returns nothing). Rows are `id` values.

### 2.1 Command-bearing ids (`button`, `toggleButton`, `dropDown`, `editBox`, `checkBox`)

| Measure | `HEAD` | Staged | Difference |
|---|---|---|---|
| Command-bearing ids | 73 | 73 | — |
| Duplicate ids within the set | 0 | 0 | — |
| In `HEAD`, absent after | — | — | **none** (empty set) |
| Invented after, absent in `HEAD` | — | — | **none** (empty set) |

The baseline in [`RibbonLayoutContractTests.cs:32-114`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:32)
is **not** copied from the new XML: it is set-equal to `HEAD`'s document and to the staged document.
The implementer's claim of 73 ids with an empty difference is **verified**.

### 2.2 `onAction` and `onChange`

| Measure | `HEAD` | Staged | Difference |
|---|---|---|---|
| `onAction` attributes | 69 | 69 | none |
| Distinct `onAction` names | 46 | 46 | **none** (empty set) |
| `onChange` attributes | 4 | 4 | none |
| Distinct `onChange` names | 4 | 4 | **none** (empty set) |

`onChange` names, unchanged: `OnPlotStartDateChange`, `OnPlotFinishDateChange`, `OnMarginCmChange`,
`OnSizeWidthCmChange`. The 46/4 split claimed by the plan (F5) and pinned at
[`RibbonLayoutContractTests.cs:117`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:117) and
[`:173`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:173) is **verified**.

### 2.3 Gate map (`id|getEnabled` over commands **and** split containers)

| Measure | `HEAD` | Staged | Difference |
|---|---|---|---|
| Map entries | 82 | 83 | **+1** |
| Split containers in the map | 9 | 10 | +1 |
| Entries whose gate **value** changed | — | — | **none** |
| Entries present before, absent after | — | — | **none** |

The single added entry is `spbCopySend|GetEnabled`
([`Ribbon.xml:321`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:321)). The claimed
83 entries and 10 splits are **verified**; the claim that "no `getEnabled` attribute value changed"
is **verified as a full set comparison**, not a spot check.

The pinned map at [`RibbonLayoutContractTests.cs:186-279`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:186)
contains exactly these 83 entries (73 commands + 10 splits).

### 2.4 All id-bearing elements

| Measure | `HEAD` | Staged |
|---|---|---|
| Id-bearing elements | 148 | 151 |
| Removed | — | `group:grpColumns`, `group:grpStyleTheme`, `group:grpPlotSize` |
| Added | — | `menuSeparator:sepPasteUndo`, `box:boxFormatColumn`, `box:boxChartDates`, `box:boxChartSize`, `splitButton:spbCopySend`, `menu:mnuCopySend` |

Every removed id is a **layout container** (a `group`), never a command. The three retired group
constants are gone from [`RibbonControlIds.cs`](../src/GanttCreator.AddIn/RibbonControlIds.cs) (the staged
diff deletes `ColumnsGroup`, `StyleThemeGroup`, `PlotSizeGroup`), and a repository-wide search for those
three constant names in `src/` and `tests/` returns no match, so a stale reference is a compile error.
**Verified.**

### 2.5 Keytips

| Measure | `HEAD` | Staged | Difference |
|---|---|---|---|
| `keytip` attributes | 74 | 74 | none |
| Distinct values | 74 | 74 | **none** (empty set) |
| New case-insensitive collisions | — | 0 | none |

**Verified**: no keytip was added, removed, duplicated or re-cased.

### 2.6 Every attribute that changed, by id

22 attribute-level changes across the 148 surviving ids:

| Kind | Count | Ids |
|---|---|---|
| `supertip` gained a "Greyed …" clause | 16 | `btnAddActivity`, `btnAddDelineator`, `btnAddMilestone`, `btnCollapseAllGroups`, `btnColumnVisibilityAll`, `btnDemoteToChild`, `btnExpandAllGroups`, `btnMoveDown`, `btnMoveUp`, `btnPromoteToParent`, `btnRemove`, `btnSendToPowerPoint`, `btnUndoPaste`, `ddnCustomStyle`, `ddnDateLabel`, `ddnDescriptionLabel` |
| `supertip` gained the Copy/Send sentence | 1 | `btnCopyEditable` |
| `supertip` "Style group" → "Format group" | 2 | `entCustomActivity`, `entCustomMilestone` |
| `size="large"` removed | 2 | `btnCopyEditable`, `btnSendToPowerPoint` |
| Group label "Labels" → "Format" | 1 | `grpLabels` |

No `screentip`, `getImage`, `getLabel`, `onAction`, `onChange`, `getEnabled` or `getVisible` value changed
anywhere. `btnCopyEditable` losing `size="large"` is correct: the size belongs on the split container, and
every existing split primary is unsized.

---

## 3. Blocking findings

### B1. "Each with a positive control" is false, and it is repeated in five places

Where:
- [`docs/work-items/R5.27-ribbon-layout-reshape.md:20`](../docs/work-items/R5.27-ribbon-layout-reshape.md:20) — "adds the eight contract facts, each with a positive control."
- [`docs/work-items/R5.27-ribbon-layout-reshape.md:105`](../docs/work-items/R5.27-ribbon-layout-reshape.md:105) — "each set assertion has a positive control that mutates the XML string and asserts the failure names the id."
- [`docs/03-ROADMAP.md:273`](../docs/03-ROADMAP.md:273) — "… split shape, menu legality and box nesting, each with a positive control".
- [`docs/REPO-MAP.md:379`](../docs/REPO-MAP.md:379) — "each with a positive control."
- [`docs/STATUS.md:1`](../docs/STATUS.md:1) — "carries a positive control for each retention check."

What happens: the file contains **three** mutation controls, not one per retention fact:
[`The_command_retention_check_names_a_deleted_control`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:319),
[`..._names_both_sides_of_a_rename`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:330) and
[`The_gate_map_check_names_a_dropped_gate`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:409).

There is **no** positive control for the `onAction` set, the `onChange` set, the eight-group set, the
split-shape fact, the menu-legality fact or the box-parent fact.

Why it matters: the repository treats the evidence record as part of the deliverable. A future reader is
told a mutation proves each pin can fail; for six pins it cannot be shown. The assertions themselves are
real and would fail on drift (I verified each baseline against `HEAD`), so this is an overstated evidence
claim, not a vacuous test. It still is a false claim shipped in four documents plus the work item.

Required correction: either add a mutation control per fact, or reword to the truth, for example:
"positive controls for the command-id set (deletion and both-sided rename) and the gate map; the
callback, group, split-shape, menu and box pins are direct set and structure assertions with no
mutation control."

### B2. The architecture doc states a gating fact that is not true

Where: [`docs/02-ARCHITECTURE.md:300-302`](../docs/02-ARCHITECTURE.md:300) — "no command was removed,
renamed or re-gated by that reshape. Every group still carries `getVisible`, and every control keep with
its own `getEnabled`."

What happens: 24 of the 73 command-bearing ids carry **no** `getEnabled` and inherit their container:
for example [`entAsPlannedActivity`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:44),
[`colType`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:109) and
[`btnColumnVisibilityAll`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:107). Pinned as `-` entries at
[`RibbonLayoutContractTests.cs:191-213`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:191).
The sentence also does not parse ("control keep with").

Why it matters: `docs/02-ARCHITECTURE.md` is a source of truth above the roadmap. A reader planning the
next gating change would believe every control is individually gated and could add a truth-table arm for a
control that is deliberately ungated.

Required correction: say what is true, for example: "Every group still carries `getVisible`, and no
existing `getEnabled` value changed; 24 command-bearing controls carry no `getEnabled` and inherit their
container's state."

---

## 4. Non-blocking findings

### N1. The Chart caption test lost one narrow guarantee (test clarity)

Where: [`GanttRibbonChartTests.cs:39-58`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:39).

The old assertion pinned `group.Descendants(labelControl)` to exactly three ids, which also proved no
caption existed elsewhere in the group. The new assertion pins each column's captions exactly, so a stray
`labelControl` added as a direct child of `grpPlotArea` would now pass. Restore one line: assert the
group-wide `labelControl` id list equals the union of the two columns. Pay back at the next edit to this
test.

### N2. One planned SuperTip clause was not added, and the record does not say so

Where: plan §5.6, row `entCriticalInterval`; shipped
[`Ribbon.xml:50`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:50).

The plan asked for "Disabled when no row can own an interval." The supertip already ends "disabled when
none can." so no change was needed. Record the "already present" ruling in the work item rather than
leaving an unmet plan row.

### N3. The planned "Export commands" disabled clause was applied to one of three

Where: plan §5.6, row "Export commands"; shipped
[`btnSendToPowerPoint`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:324) only.

`btnCopyEditable` ([`:322`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:322)) and `btnExportPng`
([`:332`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:332)) still do not say when they are greyed.
The reshape's own goal is "a grey control explains itself", so the inconsistency is worth one edit.

### N4. Stale counts in the work item

- [`R5.27-ribbon-layout-reshape.md:92`](../docs/work-items/R5.27-ribbon-layout-reshape.md:92) and `:104`:
  "reachability walk over all 148 ids". The staged document has **151** id-bearing elements; 148 was the
  pre-change count.
- [`R5.27-ribbon-layout-reshape.md:20`](../docs/work-items/R5.27-ribbon-layout-reshape.md:20): "eight
  contract facts". The class has **11** `[Fact]` methods.

### N5. The work item still carries the guard ruling that the implementation correctly broke

Where: [`R5.27-ribbon-layout-reshape.md:82-83`](../docs/work-items/R5.27-ribbon-layout-reshape.md:82) says
"The ordered `getEnabled` pin does not change … editing that pin is prohibited", while
[`:21-24`](../docs/work-items/R5.27-ribbon-layout-reshape.md:21) records that the pin did change and was
corrected. Both statements cannot stand. The edit was right (see §5), so update the guard ruling in the
same pass as B1.

### N6. Two STATUS entries disagree on the AddIn test count

Where: [`docs/STATUS.md:1`](../docs/STATUS.md:1) (superseded entry) claims "AddIn tests 1,135/1,135";
the surviving entry beneath it claims "AddIn 1,126". The previous recorded AddIn count is 1,115 and the new
class adds 11 facts, so 1,126 is arithmetically supported and 1,135 is not. Delete the superseded count or
correct it; a count nobody can reproduce weakens the entries that are accurate.

### N7. `CopySendMenu` is declared but used nowhere

Where: [`RibbonControlIds.cs:445`](../src/GanttCreator.AddIn/RibbonControlIds.cs:445). No source file, test or
script references it. Either pin the menu id in a test (the sibling `PasteActivitiesMenu` is used by
`AddRowRibbonTests`) or drop the constant.

### N8. A stale comment in the ordered gate pin still names the retired group

Where: [`GanttRibbonXmlTests.cs:384-385`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:384) —
"R5.2 adds the grpPlotTimeScale and grpPlotSize groups". `grpPlotSize` no longer exists. Comment only.

### N9. The plan contradicts itself on `btnCopyEditable`'s supertip

Plan §5.3.1 says the supertip is unchanged; plan §5.6 requires the "Open the list …" sentence. The code
follows §5.6 and the work item discloses it. No code change; note it so the next reader does not treat
§5.3.1 as the shipped truth.

---

## 5. Test-integrity verdict per edited test

| # | Test | Verdict | Evidence |
|---|---|---|---|
| 1 | `The_custom_style_selector_lives_in_the_style_group` → `The_format_group_holds_title_theme_and_custom_style` | **Stronger** | Adds the group label `"Format"`, the column id and `boxStyle`, the exact child order, the reflowed horizontal `boxCustomStyle`, the caption, the title placement, and the absence of all three retired group ids. Drops only the Style-vs-Labels separation, which no longer has meaning. |
| 2 | `Chart_group_declares_start_finish_and_scale_rows` | **Equivalent, one narrow loss** (N1) | Adds per-column placement and `boxStyle`; keeps every control assertion. No longer asserts the group-wide caption set is exactly three. |
| 3 | `Chart_group_declares_the_time_scale_dropdown` | **Stronger** | Replaces `Assert.Single(group.Descendants(ns + "dropDown"))` with the exact three-id list plus `Assert.Single(..., onAction == "OnTimeScaleChange")`. |
| 4 | `PlotSize_group_declares_dimensions_presets_and_margin` → `Chart_size_column_declares_dimensions_presets_and_margin` | **Equivalent** | Anchor moves from the literal `grpPlotSize` group to `boxChartSize`; adds `boxStyle="vertical"` and `Parent == grpPlotArea`; every control assertion from `widthBox` onwards is retained. The `"Size"` label assertion is the only one that cannot survive. |
| 5 | `AddRowRibbonTests.Ribbon_declares_the_data_group_controls` | **Stronger** | Adds `ColumnsSplitButton` to the exact split list and `OnColumnVisibilityToggleAll` to the primary actions; adds "Undo is not a direct Data child", the Paste menu's exact two buttons, and exactly one separator. |
| 6 | Two expected SuperTip strings: "the Style group" → "the Format group" | **Correct** | No group named Style survives; the pinned strings match [`Ribbon.xml:47`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:47) and [`:67`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:67). |
| 7 | Reorder of three entries in `Ribbon_declares_getEnabled_on_exactly_the_gated_controls` | **Equivalent** | The pinned **set** is identical: 46 entries before and after, `Compare-Object` returns 0 differences. Exactly 3 positions moved, all in the drop-down run: `ddnCustomStyle` moved from position 38 to 36, shifting `ddnDescriptionLabel` and `ddnDateLabel` down one. The recorded reason ("the Format merge moved the selector into the group's first column") is accurate: `ddnCustomStyle` is at [`Ribbon.xml:161`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:161), before `ddnDescriptionLabel` at `:166` and `ddnDateLabel` at `:170`. |

No test was deleted, skipped or loosened. No threshold was changed. The gate pin's reorder is a
**disclosed deviation from plan §9.1.1**, and the disclosure is precisely accurate: set unchanged, order
changed, reason correct.

---

## 6. Positive-control verdict per new fact

The brief expects four positive controls; the file contains **three**. Stated here rather than assumed.

| Control | What it does | Fails the real assertion? | Verdict |
|---|---|---|---|
| `The_command_retention_check_names_a_deleted_control` (`:319`) | Removes `btnRemove`, asserts the missing-set is exactly `[Remove]` | Yes. The real pin compares 73 ids; the mutation yields 72 and names the id. Not trivially true: it would fail if `ExpectedCommandIds` did not contain `Remove`, which I verified it does. | **Real** |
| `The_command_retention_check_names_both_sides_of_a_rename` (`:330`) | Renames `btnOpenLog`, asserts the old id is missing **and** the new id is extra | Yes. A silent rename cannot pass as a set-preserving move. | **Real** |
| `The_gate_map_check_names_a_dropped_gate` (`:409`) | Strips `getEnabled` from `btnRefreshSheet`, asserts the map records `btnRefreshSheet|-` | Yes. The real pin compares the full 83-entry map, which would then differ. It would fail if `DropGate` did nothing. | **Real** |

Facts with **no** positive control: the `onAction` set, the `onChange` set, the eight-group set, the
split-shape fact, the menu-legality fact and the box-parent fact. None of those facts is vacuous — all six
are direct comparisons against the parsed document — but the "each with a positive control" claim is
false. See B1.

---

## 7. Plan conformance

| Plan section | Status | Evidence |
|---|---|---|
| §5.2 eight groups, workflow order | **Met** | 8 groups, in order: Get started, Data, Outline, Format, Chart, Sheet, Export, Diagnostics. |
| §5.3 Data absorbs Columns before Remove | **Met** | `spbColumnVisibility` at [`Ribbon.xml:106`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:106), `btnRemove` at `:118`. |
| §5.3 Format merge (`grpLabels`, label "Format") | **Met** | [`Ribbon.xml:148-172`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:148). Group id deliberately unchanged. |
| §5.3 Chart absorbs Size, Duration last | **Met** | `boxChartDates` `:183`, `boxChartSize` `:217`, `spbDurationMode` `:258`. |
| §5.3.1 per-control deltas | **Met with two gaps** | All 17 SuperTip additions and both `size` removals match. `entCriticalInterval` clause not added (already present, N2); export clause partial (N3). |
| §5.3.2 nested boxes, with fallback recorded | **Met** | Three nested structures shipped as designed. Fallback not invoked, and no live evidence records which form loaded (owed). |
| §5.4 ten split buttons | **Met** | 10 splits, each one `button` + one non-empty `menu`, each `size="large"`, no size on the children. |
| §5.4.1 two demotions | **Met** | Undo is the last paste-menu row after `sepPasteUndo`; Send is the only Copy menu row. |
| §5.6 SuperTips | **Deviated-but-disclosed** | Wording is "Greyed …" rather than "Disabled …"; disclosed in STATUS ("gained 'greyed when …' clauses"). Two "Style group" → "Format group" edits exactly as disclosed. |
| §6 retention proof | **Met, independently verified** | §2 of this report. |
| §6.4 gating matrix | **Met** | `spbCopySend` is in the same `Mode == Ready && ActiveSheetIsGanttSheet` arm as both children ([`RibbonState.cs:284-292`](../src/GanttCreator.AddIn/RibbonState.cs:284)). |
| §7 width arithmetic | **Arithmetic verified, measurement owed** | 452 + 396 + 488 + 524 + 248 + 234 + 156 = 2,498, matching §7.3. The absolute fit is a live measurement, as the plan states. |
| §8 step commits | **Deviated-but-disclosed** | The change is staged as one unit, not nine steps. The work item's rollback sentence still says "revert of the step commits" ([`:146`](../docs/work-items/R5.27-ribbon-layout-reshape.md:146)), which does not describe what will land. |
| §9.1.1 "the pin does not change" | **Deviated-but-disclosed, and the deviation is right** | The pin changed in order only; the set is unchanged (§5 row 7). The plan's own analysis was wrong about `ddnCustomStyle`'s document position. |
| §9.1.2 five test edits | **Met** | All five, plus the gate-pin reorder disclosed separately. |
| §10.1 D1–D4 | **Open in the record, resolved in practice** | The work item marks D1–D4 "Open — human gate" ([`:68-74`](../docs/work-items/R5.27-ribbon-layout-reshape.md:68)) while the STATUS entry attributes the change to an "owner instruction 2026-12-08". Record the ruling, or the work item reads as shipped against an unanswered gate. |
| §10.2 R7 (`spbRefresh`/`spbFix` container gap) | **Met (deferred)** | Not touched; no `spbRefresh`/`spbFix` truth-table arm added. |

Undisclosed deviations: none found.

---

## 8. Evidence honesty

### 8.1 Corroborated by commands I ran

| Claim | Verdict |
|---|---|
| 73 command ids, empty set difference | **Verified** |
| 46 `onAction`, 4 `onChange`, sets unchanged | **Verified** |
| Gate map 83 entries, 10 split containers, no value changed | **Verified** |
| Three retired ids are groups; constants deleted; no stale reference in `src/`/`tests/` | **Verified** |
| Keytip set unchanged and collision-free | **Verified** |
| 8 groups with the documented labels and order | **Verified** |
| `spbCopySend` gated, with a truth-table arm on the children's predicate | **Verified** |
| 43 `GetGlyph` controls | **Verified statically** (43 unique ids carry `getImage="GetGlyph"`) |
| No Core/Office/Raster/schema/scene/export file touched; no dependency added | **Verified** from the staged file list |

### 8.2 Not verifiable in this session

I did not build, test or run a gate, because every one of those writes to the tree and the brief forbids
it. Therefore the following are **reported, not confirmed**:

- `verify-quick.ps1` PASS in 319.7 s; Release 0 warnings / 0 errors.
- Core 2,822; Office contract 1,992; AddIn 1,126; Architecture 162; Raster 131; non-live Office 39.
- 362/362 script tests, and the recorded retry after the parallel-collector flake.
- The glyph gate's 118 assets (the 43-control half is corroborated statically).
- `check-status.ps1`'s 342 hashes / 232 paths / 131 roadmap IDs / 957 evidence lines.

`verify-office.ps1` was not run, as instructed.

### 8.3 Verdict on the evidence record

**Mostly honest, with one false claim and one contradiction.**

- Accurate: the work item's "correction to §9.1.1" is exactly right, and more precise than the plan's own
  analysis (three positions, set unchanged).
- Accurate: the two SuperTip renames are disclosed and are the only two in the document.
- False: "each with a positive control" in five places (B1).
- Contradictory: 1,135 versus 1,126 in two STATUS entries (N6).
- No fabricated command output was found: every claim I could check statically is true, and the
  not-yet-run items are marked "Not run" in the work item.

---

## 9. RibbonX validity

The `microsoft-learn` tool is **not available** in this session. I did not invent or fetch any URL. The
schema-level claims therefore rest on the plan's citation and on what the document and tests can show
offline; the load itself remains a live-host question.

| Rule | Evidence in the staged document | Status |
|---|---|---|
| CT_Box permits `box` inside `box` | Plan §2.1 F26 cites the Microsoft "Box Class" page (CT_Box child list). The repository's tests cannot prove schema legality, only structure. | **Unproven offline** |
| `splitButton` = one primary `button`/`toggleButton`, then one `menu` | 10/10 splits have exactly one `button` and exactly one `menu`. Pinned at [`RibbonLayoutContractTests.cs:443-464`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:443). | **Structural pass** |
| `size="large"` on the split container, not its children | 10/10 containers have `size="large"`; no child button inside a split has `size`. | **Pass** |
| No `dropDown`/`editBox`/`comboBox` inside a `menu` | `Assert.Empty` over the document at [`:466-479`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:466); I re-checked: menus contain buttons, toggle buttons and separators only. | **Pass** |
| `menuSeparator` legal in a split's menu | Shipped before this change at the entity menus and now at [`Ribbon.xml:91`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:91). | **Pass by precedent** |
| `size` absent from `dropDown`/`checkBox`/`editBox` | Attribute diff: no `size` added anywhere. | **Pass** |
| `box` parent is `group` or `box` | [`RibbonLayoutContractTests.cs:481-493`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:481); 16 boxes verified. | **Pass (policy pin)** |

The one risk that automation cannot close: if Excel rejects the nested `box`, the whole tab fails to load.
The plan's one-edit flattening fallback is recorded but not exercised.

---

## 10. Residual risk

1. **Nested-box load and render.** Only a live Excel proves the tab loads and that the vertical boxes stack
   without extra group height. This is the highest remaining risk and the plan's own first risk.
2. **Absolute width.** 2,498 px is a model, not a measurement. The plan says it exceeds 1920 and about one
   group collapses; whether that is acceptable is D2, still open.
3. **Menu-open gate re-query (plan U5).** `btnUndoPaste` keeps `GetUndoPasteEnabled`, but it is now only
   visible after the Paste arrow opens. Whether Excel re-queries on open is a live observation.
4. **Undo reachability edge (guess, not a finding).** Undo now inherits the Paste container's
   `W+S+G` gate. If `GetUndoPasteEnabled` could be true while `SheetInitialised` is false on the active
   chart sheet, Undo would be unreachable where it was reachable before. Even if that state exists, the
   command would act on table rows that are not there, so no useful action is lost. A live check of the
   NeedsRepair-plus-armed-session state would settle it.
5. **Glyph assets.** The 43-control half of the gate is corroborated; the 118-asset half rests on the
   implementer's run.
6. **Pre-existing, untouched:** the `spbRefresh` / `spbFix` container-gate gap (plan §10.2 R7). Confirmed
   absent from this diff, correctly deferred.

---

## 11. What I would fix first

Rewrite the "each with a positive control" sentence in the work item, roadmap, REPO-MAP and STATUS to name
the three controls that exist (delete, both-sided rename, dropped gate) and to say plainly which pins have
no mutation control. It is a five-line edit, and it is the difference between an evidence record that can
be trusted on its next read and one that overstates its own coverage.
