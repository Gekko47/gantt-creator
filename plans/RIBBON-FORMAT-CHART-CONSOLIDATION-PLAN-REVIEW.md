# Ribbon Format and Chart consolidation — plan review

Status: review only. Changes no source, test, plan or `docs/STATUS.md`.

**VERDICT: Request changes.**

SCOPE: [`plans/RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md`](RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md)
(all of it), the Increment 2 append to
[`docs/work-items/R5.27-ribbon-layout-reshape.md`](../docs/work-items/R5.27-ribbon-layout-reshape.md:178),
the shipped Format and Chart XML in
[`Ribbon.xml`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:148), and the five ribbon test files.
Excluded: the Data, Outline, Sheet, Export and Diagnostics groups; the live Office gate.

**COUNTS: 2 blocking, 7 non-blocking.**

**TOP RISK:** the plan rejects the date-row consolidation on a gate argument that considers only one
possible primary, and never evaluates a layout-only reshaping that saves about 140 px with no control
change. The owner is offered "nothing" or "a new dialog" when a third, cheaper option exists.

---

## 1. How the claims were checked

The `microsoft-learn` tool is not available in this session. Instead I fetched the exact pages the plan
cites with `curl` and read the schema fragments they render. Where a claim is repeated by the
repository's own pins, I cite the pin as well.

Attempted and read:

| Claim | Result |
|---|---|
| `splitButton` child sequence | **Verified.** The `SplitButtonRegular` page renders `<xsd:element name="button" type="CT_VisibleButton"/>` and `<xsd:element name="toggleButton" type="CT_VisibleToggleButton"/>`. A split therefore accepts **either** primary. |
| `menu` children | **Verified.** The `MenuRegular` page lists `button` (`CT_ButtonRegular`), `toggleButton` (`CT_ToggleButtonRegular`), `checkBox` (`CT_CheckBox`), `gallery` (`CT_GalleryRegular`), `menuSeparator`, `splitButton` (`CT_SplitButtonRegular`) and `dynamicMenu`. A search of the same page for `CT_DropDownRegular`, `CT_EditBox` and `CT_ComboBox` returned no hits. |
| `size` on `menu` | **Verified.** The menu's attribute is `itemSize` (`ST_ItemSize`); the page contains no `AG_SizeAttributes`. |
| `size` on `gallery` | **Verified.** The `Gallery` page renders `AG_SizeAttributes`; the `GalleryRegular` page does not, and describes itself as "a gallery (2) control that is of fixed size because of its location". |
| `size` on `dropDown` | **Verified absent.** A search of the `DropDownRegular` page for `AG_SizeAttributes` returned nothing. |
| Gallery callback surface | **Not independently verified.** The plan cites the 2007 Fluent Part 3 table for this. Nothing recommended depends on it; C1 is rejected as churn. |

Two limits on what I checked, stated plainly:

- I did not read the owner's 2026-12-02 report. The "live arrow beside a dead primary" phrase is known
  to me only through the repository's paraphrase at
  [`RIBBON-LAYOUT-RESHAPE-PLAN.md:79`](RIBBON-LAYOUT-RESHAPE-PLAN.md:79).
- No live Excel host was run. Every render claim is inference.

---

## 2. Independently verified facts

### 2.1 Inventory — the 21 rows are accurate

Enumerated from the XML, not from the plan:

**Format (`grpLabels`)**, [`Ribbon.xml:148-172`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:148):

| Control | Element | In `boxFormatColumn`? |
|---|---|---|
| `btnChartTitle` | `button` | yes |
| `btnThemeSettings` | `button` | yes |
| `ddnCustomStyle` | `dropDown` | yes, inside `boxCustomStyle` |
| `ddnDescriptionLabel` | `dropDown` | no, own box |
| `ddnDateLabel` | `dropDown` | no, own box |

Five command-bearing controls, matching the plan.

**Chart (`grpPlotArea`)**, [`Ribbon.xml:182-266`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:182):

| Row | Controls |
|---|---|
| Start | `edtPlotStartDate`, `btnPlotStartCalendar`, `chkPlotStartAuto` |
| Finish | `edtPlotFinishDate`, `btnPlotFinishCalendar`, `chkPlotFinishAuto` |
| Scale | `ddnPlotTimeScale` |
| Size | `ddnSize` |
| Margin | `ddnMargin`, `edtMarginCm` |
| Dimensions | `edtSizeWidthCm` |
| Duration | `spbDurationMode` container + `btnDurationMode`, `btnDurationCalendar`, `btnDurationWorking`, `btnWorkDaySettings` |

Fifteen command-bearing controls plus one container. **5 + 15 + 1 = 21.** The plan's count and its
"9 KEEP / 12 REJECT / 0 changed" are correct; I recounted the verdict table row by row.

No control is missed. Two minor description errors, both non-blocking:

- the "Callbacks" column for the two date edit boxes includes `sizeString`, which is an attribute, not a
  callback ([plan:133](RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:133));
- `btnDurationMode` is recorded as `size` "inherits large" ([plan:144](RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:144));
  the primary carries no `size` attribute, the container does ([`Ribbon.xml:258`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:258)).

### 2.2 Gate descriptions — accurate

Every gate in §3.1/§3.2 matches the truth table and the dedicated getters:

- `ddnCustomStyle` — shared + one style-key row + at least one style
  ([`RibbonState.cs:357-360`](../src/GanttCreator.AddIn/RibbonState.cs:357)).
- `ddnDescriptionLabel`, `ddnDateLabel` — the two selection facts
  ([`RibbonState.cs:338-350`](../src/GanttCreator.AddIn/RibbonState.cs:338)).
- `ddnMargin` — shared **and** not Custom size ([`GanttRibbon.Callbacks.cs:1441`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1441)).
- `edtMarginCm` — shared, margin Custom, not Custom size
  ([`GanttRibbon.Callbacks.cs:1419-1421`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1419)).
- `edtSizeWidthCm` — shared and Custom size only
  ([`GanttRibbon.Callbacks.cs:1624`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1624)).

### 2.3 Width arithmetic — the two numbers are right, the rule is stated wrongly

The increment-1 model gives a captioned drop-down row 168 px, an edit box 80, an icon button 24, a check
box 56 and a large control 72 ([`RIBBON-LAYOUT-RESHAPE-PLAN.md:878-886`](RIBBON-LAYOUT-RESHAPE-PLAN.md:878)).
Under it:

- Format after = `boxFormatColumn` 168 + `boxDescriptionLabel` 168 + `boxDateLabel` 140 + chrome 12 = **488**
  ([`RIBBON-LAYOUT-RESHAPE-PLAN.md:915`](RIBBON-LAYOUT-RESHAPE-PLAN.md:915)).
- Chart after = `boxChartDates` 200 + `boxChartSize` 240 + duration split 72 + chrome 12 = **524**
  ([`RIBBON-LAYOUT-RESHAPE-PLAN.md:916`](RIBBON-LAYOUT-RESHAPE-PLAN.md:916)).

Both reproduce. The 168 comes from the custom-style row (widest of 64, 64 and 168). The 240 comes from
the margin row (widest of 160, 240 and 190).

But the plan states the rule as "each group's width is set by its widest remaining row"
([plan:223](RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:223)). That is not how the model works. A **vertical
box** is its widest child; a **group** is the **sum of its child boxes**. The difference matters in §5.

---

## 3. Falsification attempts

This is the part the plan's headline depends on. I tried to build a shape that keeps every capability,
keeps the current value visible, and keeps the primary acting.

### F1. Date row: Auto on the split primary, picker in the menu — **works**

The plan fixes the split primary as the calendar button and then shows that both container gates fail
([plan:92](RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:92)). It never tests the other legal primary, which
its own F14 names: "at most one `button` **or** one `toggleButton`"
([plan:73](RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:73)). I verified that sentence against the
`SplitButtonRegular` schema page.

Shape:

```xml
<box id="boxPlotStart" boxStyle="horizontal">
  <labelControl id="lblPlotStartDate" label="Start"/>
  <editBox id="edtPlotStartDate" .../><!-- unchanged -->
  <splitButton id="spbPlotStart" size="large" getEnabled="GetEnabled">
    <toggleButton id="chkPlotStartAuto" label="Auto" keytip="SA"
                  getPressed="GetPlotStartAuto" getEnabled="GetEnabled"
                  onAction="OnPlotStartAutoClick"/>
    <menu id="mnuPlotStart">
      <button id="btnPlotStartCalendar" label="Pick start date..." getImage="GetGlyph"
              keytip="SC" getEnabled="GetEnabled" onAction="OnPlotStartCalendarClick"/>
    </menu>
  </splitButton>
</box>
```

Attribute-by-attribute:

| Requirement | Result |
|---|---|
| Primary acts | Yes. It toggles Auto, exactly today's behaviour. |
| Value visible while closed | Yes. A `toggleButton` shows its pressed state on the ribbon face; the plan's own vocabulary row says "split primary … Yes, if it projects via `getLabel`/`getPressed`" ([plan:164](RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:164)). |
| Gate in the auto-on state | Correct. Container and primary share `GetEnabled`. The primary stays live, so Auto is reachable; the calendar row inside is `!auto`, which is the same predicate it has today. Nothing becomes unreachable. |
| Gate in the no-chart state | Correct. Container, primary and arrow disable together. |
| New callback | None. `onAction(control, pressed)` is exactly the `toggleButton` contract ([`RibbonCallbackSignatureTests.cs:71`](../tests/GanttCreator.AddIn.Tests/RibbonCallbackSignatureTests.cs:71)); `getPressed` is a one-argument getter. |
| New command id | None. `chkPlotStartAuto` and `btnPlotStartCalendar` keep their ids; the only new id is the layout container `spbPlotStart`. |
| Truth-table change | None. `RibbonState` already gates `PlotStartAuto` (shared) and `PlotStartCalendar` (shared + `!auto`) ([`RibbonState.cs:375-389`](../src/GanttCreator.AddIn/RibbonState.cs:375)). |
| Click cost | The picker goes from 1 click to 2. Auto stays 1. |
| Cost in auto-on | The arrow opens a menu whose only row is disabled. The primary is the recovery, so the user is not stuck; the menu is a one-row dead end in that state. |
| Contract pins that must move | `Every_split_button_is_one_primary_plus_one_non_empty_menu` asserts the primary is a `button` ([`RibbonLayoutContractTests.cs:458`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:458)) — it must accept `toggleButton`. `Chart_group_declares_start_finish_and_scale_rows` pins the two `checkBox` elements ([`GanttRibbonChartTests.cs:65-75`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:65)) — the pin follows the shape. The ordered `getEnabled` pin gains one entry, because it queries `toggleButton` but not `checkBox` ([`GanttRibbonXmlTests.cs:410-419`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:410)). |
| Live render | Unknown. No split in this repository has a toggle primary. Only Excel proves it. |

That is a **capability-preserving, callback-neutral, gate-correct** consolidation of four controls to
three, on each date row. The plan says no such shape exists. It does.

### F2. Date row: calendar primary, Auto row in the menu — the plan's "defect" is mislabelled

The plan calls the live-arrow shape "the exact 'live arrow beside a dead primary' defect the owner
reported on 2026-12-02" ([plan:92](RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:92)). The repository's record
says something narrower. The increment-1 plan's own inference is:

> "A splitButton with no `getEnabled` leaves its arrow live; for Diagnostics this is correct because the
> log item is meaningful independently of a workbook. For Copy/Send both children share one gate, so the
> container takes that gate. Avoids the 2026-12-02 'live arrow beside a dead primary' defect."
> — [`RIBBON-LAYOUT-RESHAPE-PLAN.md:79`](RIBBON-LAYOUT-RESHAPE-PLAN.md:79)

The defect was a container with **no gate**, so the arrow was live when nothing in the menu could work.
The documented fix is to gate the container on the union of the children's needs. For the date row the
union of `!auto` (picker) and shared (Auto) is shared. In the auto-on state the arrow is live and the Auto
row inside is live and ticked: a **meaningful** menu, which is exactly the Diagnostics case the same
inference permits. So the plan's citation does not support "forbidden"; it supports "acceptable".

ADR-0058 does not change that. Its rule is about recovery commands not being hidden behind the
active-sheet predicate ([`0058-ribbon-tab-context-and-active-sheet-gating.md:48-50`](../docs/adr/0058-ribbon-tab-context-and-active-sheet-gating.md:48)).
The Auto control is not a recovery command, and in F1 the control that recovers is the primary, which is
never hidden.

**Verdict on the Auto-box argument:** the plan over-applied the heuristic from the empty-menu case. The
resulting shape is not obviously worse for a human than four controls: F1 removes one control and keeps
both states visible; F2 costs one extra click on Auto and hides the tick until the arrow opens. Neither is
"a capability loss in at least one state".

### F3. Format: stacking two single-row boxes — **works, and saves about 140 px**

The plan's candidate list is entirely "turn a control into a split or a menu". It never considers a
layout-only reshaping, even though the brief permits it ("full changing of those layout shapes is
permitted", [plan:9](RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:9)) and even though §4.3's claim is about
width, not about control count.

Format has three direct children: a **three-row** column (`boxFormatColumn`) and two **one-row** boxes
([`Ribbon.xml:149-171`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:149)). Stacking the two
one-row boxes into one vertical box is two rows tall, inside the three-row group height:

```xml
<box id="boxLabelRows" boxStyle="vertical">
  <box id="boxDescriptionLabel" boxStyle="horizontal"> ... </box>
  <box id="boxDateLabel" boxStyle="horizontal"> ... </box>
</box>
```

| Measure | Before | After |
|---|---|---|
| Format width | 168 + 168 + 140 + 12 = **488** | 168 + max(168, 140) + 12 = **348** |
| Saving | — | **140 px (28.7 % of the group, 5.6 % of the 2 498 total)** |
| Controls, ids, callbacks, gates | — | **unchanged** |
| Test edits | — | **none** |
| New ids | — | one layout container id |

No test forbids it: boxes may be box children
([`RibbonLayoutContractTests.cs:481-493`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:481)),
`boxFormatColumn`'s own children are untouched
([`GanttRibbonXmlTests.cs:114-121`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:114)), and the
id and keytip counts are facts in a review, not test pins.

This is the smallest coherent shape change in the whole review: three lines of XML, no C#, no test, no
behaviour change, and a larger width saving than any single rejected candidate. §4.3 ("**None.**") and
§8 ("the only possible committed work is the optional guard and the documentation record") are wrong
because this candidate was never evaluated.

### F4. Time scale and Size with a projecting primary — capability is preserved; the reason is wrong

A split whose primary carries `getLabel` for the current value and whose menu holds the picks preserves
the closed-state projection. The plan's own C2 does exactly this for Size
([plan:255-277](RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:255)). So the verdict-table entry "**No** — the
current scale/label form disappears from the closed ribbon"
([plan:199](RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:199)) is wrong for that variant.

The real obstacle is different: a `button` primary must *do* something, and the only something is to
advance to the next value. That is new behaviour, and it is correctly escalated as D2-3. The rejection
stands; the reason column must change from "the value disappears" to "the only acting primary changes the
value".

### F5. Dynamic drop-downs — **attempt failed, rejection correct**

`ddnCustomStyle`, `ddnDescriptionLabel`, `ddnDateLabel` project a per-row list. A `dynamicMenu` is a legal
menu child but has no selected-value display, and no primary action exists (re-applying the current value
is a no-op). Cycling a per-row projection would be new behaviour with an unpredictable order. The plan is
right here.

### F6. Chart title + Theme settings — **attempt failed, rejection correct but is a judgement**

One of two peer dialogs must become a menu row, so one command loses its top-level face. That is not a
capability loss, but there is no principled primary. This is a preference, not a schema constraint; the
plan presents it as a "named failure". It happens to be the right call — increment 1 reached the same
place — but it should be labelled as the judgement it is.

---

## 4. Blocking findings

### B1. The central gate argument is a false dichotomy, and four rejections rest on it

**Where:** [plan:92](RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:92) (I2), and the verdict rows for
`btnPlotStartCalendar`, `chkPlotStartAuto`, `btnPlotFinishCalendar`, `chkPlotFinishAuto`
([plan:194-198](RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:194)).

**What the plan says:** "The date-row split is gated wrongly in **both possible forms**." The two forms it
tests both assume the split's primary is the calendar button.

**What is true:** the split's primary may be a `toggleButton` (F14, verified against the `SplitButtonRegular`
schema page). With Auto as the primary, the container and the primary share one gate, so no state has a
dead primary and no control becomes unreachable (F1 above). The value stays visible through the pressed
state, which the plan's own §3.3 accepts as a projection.

**Consequence:** four of the twelve rejections are unsupported. The plan's headline — "zero of 21
controls change, twelve candidates rejected" — is wrong for those four until the variant is evaluated.
D2-1 then offers the owner "no" or "a new dialog that retires six ids", hiding a consolidation that
retires none.

**Required correction:** add F1 to §4 as a candidate with its real costs: the picker goes from one click
to two; one structural pin must accept a `toggleButton` primary
([`RibbonLayoutContractTests.cs:458`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:458));
one existing XML pin follows the shape; the live render is unknown. Then let the owner choose between
"nothing", "the split", and "the dialog". Do not report the split as impossible.

### B2. A layout-only reshaping saves about 140 px and is never evaluated

**Where:** [plan:212-225](RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:212) (§4.3) and
[plan:425-437](RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:425) (§8).

**What the plan says:** "**None.** The recommended change set is empty… none of the rejected forms saves
width either" and "the smallest coherent diff for this increment is no layout edit".

**What is true:** the Format group's two one-row boxes can be stacked into one two-row box inside the
three-row group height, with no control, id, callback, gate or test change (F3). Width falls from 488 to
348. The user explicitly permitted layout reshaping.

**Consequence:** the plan tells the user that nothing can be done, when a three-line change achieves a
larger width reduction than any rejected candidate and carries no behavioural risk. That is a false
choice presented as a technical finding.

**Required correction:** add the reflow to §4.3 and §8, state the 140 px saving and the two-row height,
and recommend it (or record why the owner declined it). The §9 R1 risk ("a zero-change review is read as
no work done") is exactly this outcome.

---

## 5. Non-blocking findings

### N1. The verdict table's "capability preserved" column is internally inconsistent
[plan:199-200](RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:199). Time scale and Size are marked "No — the
current value disappears", while C2 in the same document shows a projecting primary that keeps it. Fix the
column and keep the real reason: the only acting primary is new behaviour (D2-3).

### N2. The "0 px" width claims are asserted without arithmetic
[plan:188-208](RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:188). Under the plan's own rule, removing the
widest row of a vertical box lets the box fall to its next-widest row. For `ddnMargin` that is 240 → 190,
so the bound is 50 px, not 0; for `ddnCustomStyle` it is 168 → 64 if the replacement row is narrower than
168. Neither is worked through. The date-row figure "+40 to +48"
([plan:194](RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:194)) also contradicts the model's large control at
72 px: replacing an icon (24) and a check box (56) with a 72 px split is −8, not +40. U3 correctly warns
that the numbers are a model, but a model still has to be applied consistently. (Inference: the +40 figure
looks like a labelled large primary, which the plan never states.)

### N3. The contract-impact table understates what a "Yes" costs
[plan:344-352](RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:344). Missing:

- retiring an edit box retires its `onChange` name from the four-name pin
  ([`RibbonLayoutContractTests.cs:173-179`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:173));
  C3 takes it to two, C4 to three. The table never mentions the `onChange` set;
- C4 must delete `Every_margin_item_id_lands_on_its_own_index`
  ([`RibbonDropdownContractTests.cs:60-61`](../tests/GanttCreator.AddIn.Tests/RibbonDropdownContractTests.cs:60)),
  which conflicts with AC7's "no test is deleted or loosened"
  ([`R5.27:100`](../docs/work-items/R5.27-ribbon-layout-reshape.md:100)). The owner should see that conflict
  before answering;
- "One new arm on the shared predicate" is wrong for C3–C5: those decisions **remove** six, two and three
  `RibbonState.IsEnabled` arms respectively, as well as adding one.

### N4. D2-1 and D2-2 do not state the fluidity cost
[plan:462-463](RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:462). The cost column says "needs a dialog" but
never says what a dialog does to the interaction: every margin or date change becomes open → edit → OK,
instead of two clicks or typing in place. For a control used while reading the chart, that is the dominant
cost, not the width. State it.

### N5. D2-3 bundles two controls with different blast radius
[plan:464](RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:464). A cycling **Size** changes a persisted workbook
setting that governs page geometry and can disable the margin controls
([`GanttRibbon.Callbacks.cs:1441`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1441)). A cycling
**Time scale** changes label density only and is trivially reversible. Offer "Time scale only" and "Size
only" as separate answers; do not make one "Yes" authorise both.

### N6. The proposed guard pin does not guard the shape that matters
[plan:393-400](RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:393). `No_split_wraps_a_check_box_or_a_gallery`
would pass F1 (no check box, no gallery), which is the shape most likely to be attempted next. Its positive
control moves `chkPlotStartAuto` into the duration menu — a shape nobody proposed. If a guard ships, pin the
actual rejected shape after B1 is settled.

### N7. The ordered-pin description is off by the two Auto boxes
[plan:80](RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:80) calls the ordered pin "the 46 `getEnabled`-bearing
commands". The pin has 46 entries, but the document has more `getEnabled`-bearing commands: `checkBox` is not
in the pin's query ([`GanttRibbonXmlTests.cs:410-419`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:410)),
so the two Auto boxes carry the attribute but are absent from the pin. This matters for any shape change:
converting a check box to a toggle button **adds** an entry to that pin. The number is right; the description
would mislead the implementer.

---

## 6. Verdict on each rejection and each decision

### 6.1 The twelve rejections

| # | Control | Plan's reason | My verdict |
|---|---|---|---|
| 1 | `btnChartTitle` | No defensible primary; one dialog would hide behind the arrow | **Upheld.** Correct, but it is a judgement (peer commands), not a constraint. |
| 2 | `btnThemeSettings` | Same | **Upheld**, same caveat. |
| 3 | `ddnCustomStyle` | Per-row dynamic list; no selected-item display; no primary action | **Upheld.** F5. |
| 4 | `ddnDescriptionLabel` | Same | **Upheld.** |
| 5 | `ddnDateLabel` | Two vocabularies; static rows would duplicate catalogue logic | **Upheld.** |
| 6 | `btnPlotStartCalendar` | No gate-correct split form | **Overturned.** F1: a gate-correct form exists. |
| 7 | `chkPlotStartAuto` | Pressed state invisible in a menu; gate trap | **Overturned.** As a split primary the pressed state is visible; the gate trap applies only to the calendar-primary form. |
| 8 | `btnPlotFinishCalendar` | Same as 6 | **Overturned.** |
| 9 | `chkPlotFinishAuto` | Same as 7 | **Overturned.** |
| 10 | `ddnPlotTimeScale` | No primary action; value disappears | **Upheld verdict, wrong reason.** The value does not disappear with a projecting primary; cycling is new behaviour. |
| 11 | `ddnSize` | No primary action; gallery is churn | **Upheld verdict, wrong reason.** C1's "same callback, no consolidation" analysis is correct. |
| 12 | `ddnMargin` | Menu cannot hold the edit box; row cannot shrink | **Upheld verdict, unproven arithmetic.** The edit box cannot move, but the row is bounded by the 190 px dimensions row, not 240 (N2). |

### 6.2 The decisions

| # | Genuine owner decision? | Honest cost? | Missing option |
|---|---|---|---|
| D2-1 | **No, as written.** It is a genuine decision only if the dialog is the only alternative; it is not (F1). | States id retirements and the Auto loss; does not state the fluidity cost. | **(c) date-row splits with no new command**, one extra click on the picker. |
| D2-2 | **Yes.** A dialog is new behaviour and retires ids. | States ids and width; omits the fluidity cost; the "current margin must be projected" note is good. | A split with a cycling margin primary, edit box kept. |
| D2-3 | **Yes.** A click that changes a persisted value is new behaviour. | States the new callback requirement; "unpredictable" is fair. | Split the question: "Time scale only" and "Size only" (N5). |
| D2-4 | **Yes.** A dialog replacing three dynamic projections is a real product change. | States ids and the projection burden; does not cost the width gain (three columns to one, roughly 300 px), so the owner cannot weigh it. | No width figure. |
| D2-5 | **Yes, but optional and low value.** | Fine. | As written, the pin misses F1 (N6). |

---

## 7. Recommended answer to the user

"Change nothing" is not defensible on this evidence, but it is not dishonest either: the plan is open that
its recommendation is empty and gives a reason per candidate. The problem is that two of those reasons are
wrong and one whole class of change was never considered. The plan reads as the architect declining the part
of the brief that was achievable at near-zero risk.

A costed menu the owner can answer in one line:

| Option | What changes | Cost | Risk |
|---|---|---|---|
| **A** | Nothing (the plan as written) | 0 | 0 |
| **B** | Stack the Description and Date rows into one two-row column in Format (F3) | ~140 px saved; 3 lines of XML; no test edits | None beyond the live render |
| **C** | **B** plus both date rows as splits: Auto on the primary, picker in the menu (F1) | Picker 1 → 2 clicks; one structural pin widened; one XML pin follows; live render unproven | Low; no command or callback changes |
| **D** | Open a new work item for the dialogs (D2-1/2/4) | Retires ids; new dialogs; biggest width | Needs its own AC set |

**Recommended: B now, and C as the answer to "consolidate the edit boxes and pickers" if the owner wants
the shape change the brief asked for. D is a product change and should not ride in R5.27.**

The single question: **"Do you want the Format reflow and the two date-row splits implemented in R5.27, or
do you want the zero-change record kept?"**

---

## 8. Residual risk, and what only a live Excel host can prove

- **A split with a `toggleButton` primary has never shipped here.** The schema allows it; Excel's rendering
  of the pressed state on a split primary is unproven. If C is chosen, it must be the first item in the
  Office gate.
- **The two-row Format column.** Box-in-box is schema-legal and already used, but the render of two boxes
  stacked inside a group whose sibling column is three rows is unproven. A group that grows taller would
  overflow the ribbon and collapse controls into a flyout.
- **All width numbers are a model.** U3 is honest about this. The ratio claims survive; the absolute values
  do not. A measurement at 1366/1920/2560 remains the only evidence.
- **The 2026-12-02 report's original wording is not in the repository.** I judged the gate argument against
  the increment-1 plan's recorded interpretation of it
  ([`RIBBON-LAYOUT-RESHAPE-PLAN.md:79`](RIBBON-LAYOUT-RESHAPE-PLAN.md:79)), not against the owner's words.
- **The increment-1 Office gate is still owed** and is not discharged by this review or by the plan.
- **No build or test was run for this review.** Every claim about behaviour is from the shipped XML, the
  truth table and the pins above.
