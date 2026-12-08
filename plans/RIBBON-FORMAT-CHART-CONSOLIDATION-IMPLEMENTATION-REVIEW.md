# Ribbon Format/Chart consolidation — implementation review (R5.27 increment 2)

Status: review only. This document changes no source, test, plan or `docs/STATUS.md`.

**VERDICT: Request changes.** One blocking item, and it is a docs/evidence contradiction, not a
defect in the product change. The XML, the gates and the tests match the owner's 2026-12-08 Option 3
ruling exactly.

SCOPE: [`Ribbon.xml`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml),
[`RibbonControlIds.cs`](../src/GanttCreator.AddIn/RibbonControlIds.cs),
[`RibbonState.cs`](../src/GanttCreator.AddIn/RibbonState.cs),
[`RibbonStateService.State.cs`](../src/GanttCreator.AddIn/RibbonStateService.State.cs),
[`RibbonLayoutContractTests.cs`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs),
[`RibbonStateGateTests.cs`](../tests/GanttCreator.AddIn.Tests/RibbonStateGateTests.cs) and the four
edited ribbon tests, the work item's `§Increment 2`, and the STATUS/REPO-MAP/ROADMAP/ARCHITECTURE
edits. Excluded: the Data, Outline, Sheet, Export and Diagnostics groups except where increment 1's
changes are needed to divide the diff; the live Excel host.

**COUNTS: 1 blocking, 6 non-blocking (P2 ×5, P3 ×1).**

**TOP RISK:** the shipped gating is right, but nothing fails if it is later narrowed, because the
truth table fails open. Deleting the two new `or` arms keeps every test green and makes both arrows
live with no workbook — a state the owner did not accept.

---

## 1. Scope caveat, and what was not run

`HEAD` is the **pre-R5.27** baseline, not the pre-increment-2 point. It still holds `grpColumns`,
`grpStyleTheme`, `grpPlotSize` and the nine-split layout. Increment 1 is staged in the same index as
increment 2, so `git diff HEAD` is increments 1+2 together.

This review therefore separates the increments three ways:

- the document's own comments, which mark every increment-2 element (`R5.27 increment 2`, for example
  [`Ribbon.xml:164`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:164));
- the increment-1 review's own count of **151** id-bearing elements
  ([`RIBBON-LAYOUT-RESHAPE-IMPLEMENTATION-REVIEW.md:86`](RIBBON-LAYOUT-RESHAPE-IMPLEMENTATION-REVIEW.md:86));
- set arithmetic between `git show HEAD:` and the working tree, reproduced in §4.

This is enough to isolate increment 2, but it is not a clean diff. A reviewer-facing slice would be
better, and the work item's statement that increment 1 is "implemented and staged, not committed"
([`R5.27:5`](../docs/work-items/R5.27-ribbon-layout-reshape.md:5)) means no commit boundary will
exist until both land.

**Not run:** build, tests, `verify-quick.ps1`, `verify-office.ps1`, and anything that writes to the
tree. Every behavioural claim below is read from the XML, the truth table and the tests. Claims that
depend on Excel's renderer are labelled as inference or unknown.

---

## 2. Before and after

### 2.1 The start date row (`Finish` is the same shape)

Before (`HEAD`, unchanged by increment 1):

```xml
<box id="boxPlotStart" boxStyle="horizontal">
  <labelControl id="lblPlotStartDate" label="Start"/>
  <editBox id="edtPlotStartDate" keytip="SD" ... getText="GetPlotStartDate"
           getEnabled="GetPlotStartDateEnabled" onChange="OnPlotStartDateChange" sizeString="dd-mmm-yy"/>
  <button id="btnPlotStartCalendar" label="Start date" showLabel="false" keytip="SC"
          getImage="GetGlyph" getEnabled="GetEnabled" onAction="OnPlotStartCalendarClick"/>
  <checkBox id="chkPlotStartAuto" label="Auto" keytip="SA" getPressed="GetPlotStartAuto"
            getEnabled="GetEnabled" onAction="OnPlotStartAutoClick"/>
</box>
```

After ([`Ribbon.xml:196-214`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:196)):

```xml
<box id="boxPlotStart" boxStyle="horizontal">
  <labelControl id="lblPlotStartDate" label="Start"/>
  <editBox id="edtPlotStartDate" .../>                              <!-- unchanged -->
  <splitButton id="spbPlotStart" size="large" getEnabled="GetEnabled">
    <button id="btnPlotStartCalendar" label="Start date" showLabel="false" keytip="SC"
            getImage="GetGlyph" getEnabled="GetEnabled" onAction="OnPlotStartCalendarClick"/>
    <menu id="mnuPlotStartDate">
      <checkBox id="chkPlotStartAuto" label="Auto" keytip="SA" getPressed="GetPlotStartAuto"
                getEnabled="GetEnabled" onAction="OnPlotStartAutoClick"/>
    </menu>
  </splitButton>
</box>
```

The `Finish` row mirrors it at
[`Ribbon.xml:215-225`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:215), with
`spbPlotFinish` / `mnuPlotFinishDate` and the same attributes.

### 2.2 Format

Before: the group held three child boxes (`boxFormatColumn`, `boxDescriptionLabel`,
`boxDateLabel`), each taking its own group slot. After: the two one-row boxes sit inside a new
vertical `boxFormatRows`
([`Ribbon.xml:168-177`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:168)). The three-row
`boxFormatColumn` is untouched
([`Ribbon.xml:149-163`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:149)).

Width, under the plan's own model (as reproduced in
[`RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN-REVIEW.md:106-111`](RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN-REVIEW.md:106)):

| Measure | Before | After |
|---|---|---|
| Format width | 168 + 168 + 140 + 12 = **488 px** | 168 + max(168, 140) + 12 = **348 px** |
| Group height | 3 rows | 3 rows (the new column is 2) |

This is model-plausible and nothing contradicts it. It is **not a measurement**; see §8.

### 2.3 Capability table

| Capability | Before | After | Verdict |
|---|---|---|---|
| Type an explicit date | `edtPlotStartDate` direct | same control, byte-identical attributes ([`Ribbon.xml:198`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:198)) | **Preserved** |
| Pick a date | 1 click on the icon button | 1 click on the same button, now the split primary ([`Ribbon.xml:209`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:209)) | **Preserved** |
| Toggle Auto | 1 click on the visible check box | 2 clicks: arrow, then the row ([`Ribbon.xml:211`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:211)) | **Preserved, cost +1 click** |
| Auto reachable while checked | yes | yes: the container and the row carry the Auto arm | **Preserved** |
| See whether Auto is on, menu closed | tick on the ribbon face | **not visible** | **Lost** |

**Does an Auto check box inside a menu show its tick while the menu is closed? No.** The closed
ribbon can only render what the split container or its primary expose. `spbPlotStart` carries only
`size` and `getEnabled` ([`Ribbon.xml:208`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:208)).
Its primary is a plain `button` with a static `label="Start date"` and no `getLabel` or `getPressed`
([`Ribbon.xml:209`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:209)). The only
`getPressed="GetPlotStartAuto"` in the document is on the menu row itself
([`Ribbon.xml:211`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:211)). So the tick exists
only while the menu is open. This is an inference about Excel's renderer, but it follows from the
attributes the document exposes: there is no projection to render.

This loss is inherent to the ruled shape, and the plan review had already costed it ("hides the tick
until the arrow opens",
[`RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN-REVIEW.md:196`](RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN-REVIEW.md:196)).
It is not an implementation defect. The work item under-states it; see N6.

---

## 3. Gating analysis

The three predicates are exactly what the ruling describes:

| Element | Predicate | Where |
|---|---|---|
| `spbPlotStart` / `spbPlotFinish` | `HasActiveWorkbook && SheetInitialised && ActiveSheetIsGanttSheet` | [`RibbonState.cs:378-383`](../src/GanttCreator.AddIn/RibbonState.cs:378) |
| primary `btnPlotStartCalendar` / `btnPlotFinishCalendar` | same **and** `!PlotStartAuto` / `!PlotFinishAuto` | [`RibbonState.cs:391-394`](../src/GanttCreator.AddIn/RibbonState.cs:391) |
| menu row `chkPlotStartAuto` / `chkPlotFinishAuto` | same shared arm | [`RibbonState.cs:378-383`](../src/GanttCreator.AddIn/RibbonState.cs:378) |

Let `S = HasActiveWorkbook ∧ SheetInitialised ∧ ActiveSheetIsGanttSheet`, and `A = PlotStartAuto`.

| State | Container | Primary | Menu row | Edit box | Agreement |
|---|---|---|---|---|---|
| `S ∧ A` | enabled | **disabled** | enabled | disabled | The accepted trade: live arrow beside a dead primary |
| `S ∧ ¬A` | enabled | enabled | enabled | enabled | All agree |
| `¬S` (no workbook / not initialised / other sheet) | disabled | disabled | disabled | disabled | All agree |

**Failure mode the owner did not accept:** it does not exist in the shipped code. The primary's
predicate is a strict subset of the container's (`S ∧ ¬A ⊆ S`), so there is no state where the
container is disabled and the picker would be enabled. The Auto row's predicate is unchanged from
before the increment, and the container now carries the same predicate, so whenever Auto is enabled
the arrow is live and Auto is reachable. Nothing traps Auto.

**The latent form of that failure mode does exist.** `IsEnabled` ends with `_ => true`
([`RibbonState.cs:421`](../src/GanttCreator.AddIn/RibbonState.cs:421)), and the state service
delegates every non-toggle id straight to it
([`RibbonStateService.State.cs:1084-1094`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:1084)).
If the two new `or` arms were deleted, both containers would resolve to `true` in **every** state —
live arrows with no workbook, beside dead primaries. No current test fails, because the only new
fact asserts the enabled direction. That is N1.

---

## 4. Retention reconciliation

Derived directly from `git show HEAD:src/GanttCreator.AddIn/RibbonResources/Ribbon.xml` and the
working tree, not from the implementer's list.

| Set | HEAD | Working tree | Difference |
|---|---|---|---|
| Command ids (`button`/`toggleButton`/`dropDown`/`editBox`/`checkBox`) | 73 | 73 | **empty both directions** |
| Distinct `onAction` names | 46 | 46 | **empty** |
| Distinct `onChange` names | 4 | 4 | **empty** |
| `id\|getEnabled` map (commands + split containers) | 82 entries | 85 entries | additions only: `spbPlotStart\|GetEnabled`, `spbPlotFinish\|GetEnabled` (increment 2); `spbCopySend\|GetEnabled` (increment 1). No value changed, none removed |
| Split buttons | 9 | 12 | `+spbCopySend` (inc 1), `+spbPlotStart`, `+spbPlotFinish` (inc 2) |
| `checkBox` elements | 2 | 2 | unchanged; both moved into menus |
| Id-bearing elements | 148 | 156 | +11 / −3 across both increments |
| Keytip map | — | — | **identical** |
| Screentip map | — | — | **identical** |
| Supertip map | — | — | 46 differences vs HEAD; four are increment 2's date-row controls, the rest are increment 1's "greyed when …" pass |

The eleven id additions less the three retired group ids (`grpColumns`, `grpStyleTheme`,
`grpPlotSize`) take 148 to 156. Increment 1 accounted for 151 of those
([`RIBBON-LAYOUT-RESHAPE-IMPLEMENTATION-REVIEW.md:86`](RIBBON-LAYOUT-RESHAPE-IMPLEMENTATION-REVIEW.md:86)).
**156 − 151 = 5**, and the five are exactly `boxFormatRows`, `spbPlotStart`, `mnuPlotStartDate`,
`spbPlotFinish`, `mnuPlotFinishDate`.

**The retention claim is corroborated in full:** 73 ids unchanged, both callback sets unchanged,
no `getEnabled` attribute changed, five container ids added, nothing removed.

The four supertip edits are deliberate and helpful: each disabled picker now says "open this
button's list to change that" ([`Ribbon.xml:209`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:209),
[`Ribbon.xml:220`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:220)). That is the
discoverability fix the accepted trap needs. The work item's "Unchanged" sentence lists keytips and
screentips but not supertips, so it makes no false claim — but the edits should be recorded in the
increment note.

---

## 5. Test integrity

| Fact | Verdict | Reasoning |
|---|---|---|
| `Every_command_keeps_its_id` | **Equivalent** | Set and count unchanged; independently reproduced in §4 |
| `The_command_retention_check_names_a_deleted_control` / `…_both_sides_of_a_rename` | **Equivalent** | Positive controls untouched |
| `Every_callback_name_is_retained_and_resolves` | **Equivalent** | 46/4 sets unchanged, confirmed by direct comparison |
| `Every_control_and_split_container_keeps_its_gate_attribute` | **Stronger** | Gains exactly the two new container entries; no existing entry re-valued ([`RibbonLayoutContractTests.cs:279-280`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:279)) |
| `The_gate_map_check_names_a_dropped_gate` | **Equivalent** | Untouched |
| `The_tab_declares_the_eight_reshaped_groups` | **Stronger** | Adds the retired-group negative; set unchanged |
| `Every_id_bearing_element_still_hangs_off_the_tab` | **Equivalent** | Untouched |
| `Every_split_button_is_one_primary_plus_one_non_empty_menu` | **Equivalent** | `Assert.Equal(12, …)` is correct (direct count 12). It still passes with a `checkBox` row because it only requires the menu to be non-empty ([`:497`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:497)); it still requires the primary to be a `button` ([`:492-495`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:492)), so it does **not** silently accept the plan review's toggle-primary alternative |
| `No_dropdown_editbox_or_combobox_sits_inside_a_menu` | **Equivalent** | Untouched; still passes with a `checkBox` row |
| `Every_box_is_a_group_child_or_a_box_child` | **Equivalent** | Untouched; accepts the new `boxFormatRows` because it is a box inside a group |
| `The_date_rows_keep_the_picker_direct_and_put_auto_in_its_menu` | **Stronger, design-specific** | It fails on the plan review's F1 shape: a toggle primary leaves `split.Elements(ns + "button")` empty, and a picker in the menu leaves no `checkBox` child ([`:451-478`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:451)). It is a real pin, not a restatement. It does not assert the gate arm values; that is the next fact's job |
| `The_date_splits_stay_enabled_while_auto_is_checked` | **Stronger, incomplete** | It proves the accepted trade and **would fail** if either container moved to the `!auto` arm, because it asserts container `true` while the picker is `false` ([`RibbonStateGateTests.cs:117-123`](../tests/GanttCreator.AddIn.Tests/RibbonStateGateTests.cs:117)). It would **not** fail if the arms were deleted, because of the fail-open default. See N1 |
| Edited `GanttRibbonChartTests` facts | **Stronger** | The flat label list became per-column lists; the single-drop-down count became an exact three-id list plus a single time-scale action; the size fact gained a `boxChartSize` type/parent assertion ([`GanttRibbonChartTests.cs:39-63`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:39)). The Auto and edit-box pins survive unchanged and are location-independent ([`:65-91`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:65)) |
| Edited `The_format_group_holds_title_theme_and_custom_style` | **Stronger** | Adds the column child list, the caption, the chart-title containment and the retired-group negative |
| Edited `AddRowRibbonTests` Data fact | **Stronger** | Adds the Columns split and pins `Undo paste` as the Paste menu's last row |
| Ordered `getEnabled` pin (`GanttRibbonXmlTests`) | **Equivalent** | Query covers `button`/`toggleButton`/`dropDown`/`menu`/`editBox` only ([`GanttRibbonXmlTests.cs:410-419`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:410)); no entry added or removed by increment 2 |

No assertion was deleted, skipped or loosened. `git diff HEAD -- tests/` shows only the changes
above.

`RibbonCallbackSignatureTests` still holds for a `checkBox` in a menu: its rules key on the element
name, not the location, and `checkBox onAction` is `(IRibbonControl, bool)`
([`RibbonCallbackSignatureTests.cs:72`](../tests/GanttCreator.AddIn.Tests/RibbonCallbackSignatureTests.cs:72)).
`OnPlotStartAutoClick` already had that shape as a top-level check box. (Inference: not executed.)

---

## 6. Findings

### 6.1 Blocking

#### B1 (P1). The submission states two different results for the same gate

**Where:** [`docs/STATUS.md:2`](../docs/STATUS.md:2) and the implementation handoff.

**What happens:** the STATUS entry says "Not run for this increment: `verify-quick.ps1` (next
step)". The handoff claims "`verify-quick.ps1` **PASS in 295.3 s**", with AddIn 1,128 and 452/452
ribbon-filtered. Both cannot be true.

**Why it matters:** the repository's evidence rule is that a command is not recorded as run without
its observed output, and `STATUS.md` is the durable record. A reader of the docs today concludes the
gate is owed; a reader of the handoff concludes it passed. The `295.3 s` figure appears nowhere in
the repository.

**Proof:** the two quoted lines. I did not run the gate, so I cannot decide which is right.

**Fix:** either record the observed run in `STATUS.md` with its numbers, or withdraw the PASS claim
from the handoff. Nothing else in this review blocks the commit.

### 6.2 Non-blocking

#### N1 (P2). The new container arm has no failing-state test, and the truth table fails open

**Where:** [`RibbonState.cs:378-383`](../src/GanttCreator.AddIn/RibbonState.cs:378) and
[`RibbonState.cs:421`](../src/GanttCreator.AddIn/RibbonState.cs:421).

**What happens:** both containers are on the shared arm, which is correct. But `IsEnabled` answers
`true` for any id it does not name. Delete the two `or` arms and every test still passes, while both
arrows stay live with no workbook — worse than the state the owner accepted.

**Why it matters:** the accepted trade is pinned in one direction only. The guard the increment
added protects against `!auto` (good) but not against the arm disappearing (the actual regression
risk when a later tidy-up "simplifies" the switch).

**Fix:** add the complement to the same fact. Same behaviour, one new assertion pair.

```csharp
[Fact]
public void The_date_splits_close_with_the_auto_arm_when_there_is_no_workbook()
{
    RibbonStateService service = ArmedWithTableRead(
        new TestExcelApplicationAdapter { ActiveWorkbook = false },
        GanttTableReadOutcome.Ok([]));
    service.SetCatalogueWriter(null);
    try
    {
        Assert.False(service.GetEnabled(RibbonControlIds.PlotStartDateSplit));
        Assert.False(service.GetEnabled(RibbonControlIds.PlotFinishDateSplit));
    }
    finally
    {
        RibbonStateService.Reset();
    }
}
```

The positive control for the guard is the deletion itself: remove either arm and this fact must go
red. If the helper's no-workbook shape differs, use the closest existing no-workbook fact as the
template; the point is the assert, not the fixture.

#### N2 (P2). The Format reflow is not pinned by any fact

**Where:** [`Ribbon.xml:168`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:168). No test
mentions `boxFormatRows`; the only guard that touches it is
`Every_box_is_a_group_child_or_a_box_child`, which any box nesting satisfies.

**What happens:** half of this increment — the 140 px saving — can be reverted by moving the two
boxes back beside the column, and every test stays green.

**Why it matters:** the date-row half got a dedicated structural pin; the Format half got none. A
later layout pass cannot tell whether the reflow is intentional.

**Fix:** extend the Format fact with the group's box children and the new column's two rows. It fails
on the pre-increment shape.

```csharp
Assert.Equal(
    ["boxFormatColumn", "boxFormatRows"],
    format.Elements(ns + "box").Select(element => (string?)element.Attribute("id")));

XElement rows = Assert.Single(
    format.Elements(ns + "box"),
    element => (string?)element.Attribute("id") == "boxFormatRows");
Assert.Equal(
    ["boxDescriptionLabel", "boxDateLabel"],
    rows.Elements(ns + "box").Select(element => (string?)element.Attribute("id")));
```

#### N3 (P2). Two docs carry stale counts for the contract suite

**Where:** [`docs/03-ROADMAP.md:273`](../docs/03-ROADMAP.md:273) ("has eleven facts", "all ten split
containers") and [`docs/REPO-MAP.md:380`](../docs/REPO-MAP.md:380) ("has eleven facts").

**What happens:** the shipped suite has **12** facts and **12** split containers
([`RibbonLayoutContractTests.cs:480-501`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:480),
[`:269-280`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:269)).

**Why it matters:** the roadmap row is the acceptance record. A reviewer counting facts to check the
claim finds a mismatch and has to re-derive which side is wrong, as this review did.

**Fix:** "twelve facts" and "all twelve split containers" in both files.

#### N4 (P2). "Overturned two of its twelve rejections" is wrong on the review's own table

**Where:** [`R5.27:189`](../docs/work-items/R5.27-ribbon-layout-reshape.md:189) and
[`docs/STATUS.md:2`](../docs/STATUS.md:2).

**What happens:** the plan review's §6.1 marks **four** of the twelve rejections "Overturned" — the
two pickers and the two Auto boxes
([`RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN-REVIEW.md:385-388`](RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN-REVIEW.md:385));
its own blocking finding says "four of the twelve rejections are unsupported"
([`:281`](RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN-REVIEW.md:281)).

**Why it matters:** it undercounts the evidence base for the owner's decision. The shipped change
rests on four overturned rejections, not two.

**Fix:** say "four control-level rejections across the two date rows", or "both date rows, four
controls".

#### N5 (P2). The architecture doc now over-generalises split gating

**Where:** [`docs/02-ARCHITECTURE.md:302-303`](../docs/02-ARCHITECTURE.md:302).

**What happens:** it says "the controls that inherit their split's gate (menu rows and split
primaries) still inherit it". That is true for `spbCopySend`, and **false for the two date splits**:
their primaries keep the `!auto` arm while the container carries the Auto arm. That difference is
the whole ruling.

**Why it matters:** this is the sentence a future maintainer will read before "fixing" the mismatch.
Acting on it traps the picker in the accepted state and defeats the ruling.

**Fix:** add one clause: "except the two date splits, whose primary keeps its `!auto` gate while the
container carries the Auto gate (owner ruling 2026-12-08)".

#### N6 (P3). The work item does not state the one capability that is lost

**Where:** [`R5.27:196-204`](../docs/work-items/R5.27-ribbon-layout-reshape.md:196).

**What happens:** it says "Auto moves one click down", which is true, but not that the tick is
invisible while the menu is closed. §2.3 above shows that is the only capability that does not
survive.

**Why it matters:** the ruling accepted the shape; it did not put the visibility loss on the record.
The next reviewer will re-derive it, as this one did.

**Fix:** one sentence after "Auto moves one click down": "Its tick is visible only while the menu is
open; the closed ribbon no longer shows whether Auto is on."

### 6.3 Adjacent risk, outside this increment

Every split in the document — the ten that shipped before this increment and the two date splits —
carries no `keytip` on the container, while each primary carries one (`SC`/`FC` for the date rows).
The new rows therefore follow the existing pattern rather than introducing a new one. Whether Excel
surfaces a primary's keytip at the top level for a keytip-less split is unverified; it is
pre-existing, and the live gate can check it once.

---

## 7. Docs honesty verdict

**Broadly honest, specific, and right about the change; wrong about three counts and one
generalisation, and contradictory about one gate result.**

| Claim | Source | Corroborated? |
|---|---|---|
| Format reflow stacks the two label rows in `boxFormatRows` | [`R5.27:191-193`](../docs/work-items/R5.27-ribbon-layout-reshape.md:191) | **Yes** ([`Ribbon.xml:168`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:168)) |
| Both date rows are splits with the picker primary and Auto as the menu row | [`R5.27:194-197`](../docs/work-items/R5.27-ribbon-layout-reshape.md:194) | **Yes** ([`Ribbon.xml:208-225`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:208)) |
| The container carries the Auto arm; the arrow is live beside a disabled primary | [`R5.27:198-204`](../docs/work-items/R5.27-ribbon-layout-reshape.md:198) | **Yes** ([`RibbonState.cs:378-394`](../src/GanttCreator.AddIn/RibbonState.cs:378)) |
| 73 ids, 46 `onAction`, 4 `onChange`, every `getEnabled` value unchanged | [`R5.27:205-206`](../docs/work-items/R5.27-ribbon-layout-reshape.md:205), [`STATUS.md:2`](../docs/STATUS.md:2) | **Yes** (§4) |
| Five container ids added, nothing removed | [`R5.27:207-208`](../docs/work-items/R5.27-ribbon-layout-reshape.md:207), [`REPO-MAP.md:371-372`](../docs/REPO-MAP.md:371) | **Yes**: 156 − 151 = 5 |
| "verify-quick.ps1 (next step)" / "PASS in 295.3 s" | [`STATUS.md:2`](../docs/STATUS.md:2) / handoff | **Contradiction** — B1 |
| "eleven facts", "all ten split containers" | [`ROADMAP:273`](../docs/03-ROADMAP.md:273), [`REPO-MAP:380`](../docs/REPO-MAP.md:380) | **No** — 12 and 12 (N3) |
| "overturned two of its twelve rejections" | [`R5.27:189`](../docs/work-items/R5.27-ribbon-layout-reshape.md:189), [`STATUS.md:2`](../docs/STATUS.md:2) | **No** — four (N4) |
| Split primaries still inherit the split's gate | [`02-ARCHITECTURE.md:302-303`](../docs/02-ARCHITECTURE.md:302) | **No** for the date splits (N5) |

The work item's closing note that `size` on a `dropDown` is now proven absent
([`R5.27:219-222`](../docs/work-items/R5.27-ribbon-layout-reshape.md:219)) is corroborated by the
plan's schema citation and is a real closure of an increment-1 unknown.

---

## 8. Width claim, and what only a live host can prove

### 8.1 The 488 → 348 claim

The shipped structure reproduces the review's model exactly: a 3-row column beside a 2-row column,
with the group's width being the sum of its child boxes. Under that model the saving is 140 px
(28.7 % of Format). It is **plausible and unproven**. The plan's own U3 says the absolute numbers are
a model, not a measurement; the model also predicts the Chart date rows narrow by about 8 px
(icon 24 + check box 56 → large 72), which is likewise unmeasured. Flag both as hypotheses until the
Office gate measures 1366 / 1920 / 2560 px.

### 8.2 Residual risk, in order

1. **`size="large"` on a split inside a horizontal box has no precedent here.** The two new splits
   are the only large elements inside a `box` in the document; every other large control is a direct
   group child. If Excel honours `large` inside a one-row box, each date row may grow taller and the
   Chart group may exceed its three-row height, which is how a group collapses into a flyout. If
   Excel ignores it, the ruling's "large primary" does not render as ruled. Only the host settles it.
2. **`checkBox` as a `menu` child.** Supported by the `MenuRegular` schema citation used by the plan
   ([`plan:74`](RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:74)) and independently re-read by the plan
   review ([`RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN-REVIEW.md:33`](RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN-REVIEW.md:33)):
   the menu children include `checkBox` of type `CT_CheckBox`. The `microsoft-learn` tool is not
   available in this session, so this is **not re-verified here**. There is no offline schema
   validator in the repository; the tests use `XDocument.Parse`, which accepts any well-formed XML.
3. **`showLabel="false"` on a split primary.** The plan's verified citation says the split's primary
   is a `button` of type `CT_VisibleButton`
   ([`plan:73`](RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:73)). That the type inherits the ordinary
   button's `showLabel` is an **inference**; the repo has no shipped `showLabel` on a split primary
   and no attribute list for `CT_VisibleButton`. If the inference is wrong, the whole tab fails to
   load.
4. **The closed-state Auto signal is gone.** Behaviour, not render. It is the ruled shape, and it
   should be on the record (N6).
5. **Increment 1's Office gate is still owed,** and this increment adds two items to it.

### 8.3 The exact live-host checklist for this increment

- The tab loads at all (proves 2 and 3 above).
- Each date split renders; the primary opens the calendar in one click.
- With Auto checked, the primary is greyed and the arrow is live; opening it shows a ticked `Auto`
  row; clicking it unchecks Auto and re-enables the picker and edit box.
- The Chart group does not grow taller than three rows, and no group drops into a flyout at
  1366 / 1920 / 2560 px.
- The Format group's measured width is recorded, not asserted.

NEXT: code mode applies B1 (docs/evidence) and optionally N1–N6; a human runs the Office checklist in
§8.3. This mode re-reviews only if the XML or the gate arms change.
