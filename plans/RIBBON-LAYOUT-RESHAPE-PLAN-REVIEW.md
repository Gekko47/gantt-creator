# Review — Ribbon layout reshape plan

Reviewer: code-review mode. Date: 2026-12-08.
Scope: [`plans/RIBBON-LAYOUT-RESHAPE-PLAN.md`](RIBBON-LAYOUT-RESHAPE-PLAN.md), the shipped ribbon
[`src/GanttCreator.AddIn/RibbonResources/Ribbon.xml`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml),
the callback and gating code it names, the pinned ribbon tests, and the eight ADRs listed in the brief.
Excluded from scope: chart rendering, scene model, worksheet schema, export fidelity, and the
`RibbonGlyphCatalog` pipeline beyond the question of whether it breaks.

**Tool limitation, stated up front.** The `microsoft-learn` documentation tool is **not available in this
session**. I therefore could not open the Microsoft pages the plan cites. Where the repository itself
proves a RibbonX construct (the shipped `Ribbon.xml` loads in Excel today), I used that as the stronger
evidence and say so. Where it does not, I say the construct is unproven rather than guessing. The single
construct that matters is marked B3.

**Process note.** I modified nothing except this file. No source, test, script, or `docs/STATUS.md`
change was made.

---

## 1. Verdict

**Request changes.**

The inventory work is unusually good. I reproduced the 11-group list, the 73 command-bearing ids, the
per-type counts, the 42 top-level count and the 31 menu-only count independently, and every one matched.
All 46 distinct `onAction` names resolve to `public` methods on `GanttRibbon`. The retention proof holds:
no command is removed, renamed, re-gated, or re-keytipped by this design.

Five things must be corrected before implementation. Two of them are wrong facts about the code and tests
it plans to change, and each produces a red gate on the first commit. One is a recovery-path design whose
correctness the plan itself declares unknown. One is the only structural construct the plan introduces
without proving it is legal — and its failure mode is the whole tab disappearing. One is a missing work
item, which the repository's own protocol makes a stop condition.

---

## 2. Verified facts

Everything in this section I checked myself. Where the plan is right, it is right.

### 2.1 Inventory (independently recounted from the XML)

Command used: PowerShell `XmlDocument` select over
[`Ribbon.xml`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:1), grouping by local name.

| Claim | Plan | Measured | Verdict |
|---|---|---|---|
| Groups | 11 | 11 | ✅ [`Ribbon.xml:14,20,91,116,129,146,162,202,247,293,308`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:14) |
| Command-bearing controls | 73 | 73 (54 `button` + 7 `toggleButton` + 6 `dropDown` + 4 `editBox` + 2 `checkBox`) | ✅ |
| `button` / `toggleButton` / `dropDown` / `editBox` / `checkBox` | 54 / 7 / 6 / 4 / 2 | 54 / 7 / 6 / 4 / 2 | ✅ |
| `splitButton` / `menu` / `menuSeparator` / `box` / `labelControl` | 9 / 9 / 7 / 13 / 12 | 9 / 9 / 7 / 13 / 12 | ✅ |
| "135 id-bearing elements" | 135 | 135 excluding `<item>`; **148** including the 13 `item` ids | ⚠️ see N1 |
| Top-level command-bearing | 42 | 42, under the rule "not inside a menu" | ✅ |
| Menu-only commands | 31 | 31 (9+5+3+1+6+3+1+1+2) | ✅ |
| Distinct `onAction` | **50** | **46** | ❌ see B1 |

The 42 reproduces only if the six Outline buttons inside `box` containers count as top-level. That is a
defensible definition ("not inside a menu"), but the plan never states it.

### 2.2 Callback reality

- 69 `onAction` attributes, 46 distinct names. All 46 exist as `public void <Name>(...)` on
  [`GanttRibbon`](../src/GanttCreator.AddIn/GanttRibbon.cs:21). Verified by reflecting over every `.cs`
  file in `src/GanttCreator.AddIn`.
- The plan renames no callback and deletes no callback. Confirmed against its §5.3, §6.1 and §6.2.
- The 4 `onChange` names (`OnPlotStartDateChange`, `OnPlotFinishDateChange`, `OnMarginCmChange`,
  `OnSizeWidthCmChange`) exist and are arity-checked by
  [`RibbonCallbackSignatureTests.cs:45-76`](../tests/GanttCreator.AddIn.Tests/RibbonCallbackSignatureTests.cs:45).

### 2.3 RibbonX legality of the proposed structures

| Construct | Legal? | Evidence |
|---|---|---|
| `size="large"` on `splitButton` | **Proven** | Nine instances ship today, e.g. [`Ribbon.xml:31`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:31); pinned at [`GanttRibbonXmlTests.cs:170`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:170) |
| `menuSeparator` inside the `menu` of a `splitButton` | **Proven** | [`Ribbon.xml:34`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:34) inside `mnuAddActivity` inside `spbAddActivity` |
| `splitButton` = one `button` then one `menu` | **Proven** | All nine, pinned at [`AddRowRibbonTests.cs:42-43`](../tests/GanttCreator.AddIn.Tests/AddRowRibbonTests.cs:42) |
| `getEnabled` on a menu item | **Proven** | [`Ribbon.xml:41`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:41) (`entCriticalInterval`) |
| `box` nested inside `box` | **Unproven** | No nested box ships. See B3 |
| `size` on `dropDown` / `checkBox` / `editBox` | Not used | Plan §5.3.1 avoids it; the design is safe whether or not the attribute is legal |
| `menuSeparator` with an `id` | **Proven** | [`Ribbon.xml:34`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:34) |

No Open XML SDK package and no `.xsd` exist anywhere in the repository, so there is no offline schema
validator to lean on. `verify-quick.ps1` cannot catch a schema violation; only a live load can.

### 2.4 ADR compliance of the three merges

| ADR | Clause | Result |
|---|---|---|
| ADR-0056 | Modes and group visibility ([`0056:34-63`](../docs/adr/0056-ribbon-first-run-critical-interval-and-append-to-end.md:34)) | **No conflict.** Get started keeps its single large button; Diagnostics stays visible in every mode |
| ADR-0058 | Tab never contextual, tab visible in every mode, `ActivateTab` after refresh only ([`0058:37-57`](../docs/adr/0058-ribbon-tab-context-and-active-sheet-gating.md:37)) | **No conflict.** Single tab retained; D5 correctly lists the two-tab option as rejected |
| ADR-0058 | Recovery commands never gated on the active sheet ([`0058:48-50`](../docs/adr/0058-ribbon-tab-context-and-active-sheet-gating.md:48)) | **Conditional.** Gating is preserved, but Open log is placed behind a disabled primary. See B2 |
| ADR-0063 | One glyph per control, generated catalogue keyed by id ([`0063:23`](../docs/adr/0063-ribbon-glyph-palette-and-office-theme-probe.md:23)) | **No conflict.** New containers carry no `getImage`; the checker keys only on `getImage="GetGlyph"` ([`check-ribbon-glyphs.ps1:241`](../scripts/check-ribbon-glyphs.ps1:241)) |
| ADR-0065 | D3: Columns split gated on workbook + initialised + Gantt sheet only, "never on selection" ([`0065:55-62`](../docs/adr/0065-zero-visible-columns.md:55)) | **Gate preserved**, `RibbonState.IsEnabled` still names `ColumnsSplitButton` ([`RibbonState.cs:410`](../src/GanttCreator.AddIn/RibbonState.cs:410)). Placement cost is N5 |
| ADR-0059 / 0064 | Visible column order | **Untouched.** No column moves |
| ADR-0078 | Duplicate chart creates the second chart | **Untouched.** Duplicate stays in Sheet |
| ADR-0061 | Initialise presents the chart surface | **Untouched.** Get started unchanged |

The plan's rule 3 in §5.1 — "A merge is only allowed when the visibility predicates are identical" — is
the correct rule, and it applies it correctly: the three merged groups all sit in the same
`Mode != RibbonMode.FirstRun` arm ([`RibbonState.cs:435-442`](../src/GanttCreator.AddIn/RibbonState.cs:435)).
No merge silently changes a visibility predicate.

### 2.5 Width arithmetic

I recomputed every row of §7.2 and §7.3 from the plan's own symbols.

- Before total: **3 514** ✅. After total: **2 418** ✅. Delta: **−1 096 (−31.2 %)** ✅.
- Group count 11 → 8 ✅. Top-level 42 → 39 ✅. Splits 9 → 11 ✅. Menus 9 → 11 ✅.
- Menus with more than one item 6 → 7 ✅ (only `mnuPasteActivities` crosses the line).
- One row error: `btnRemove` carries `size="large"` ([`Ribbon.xml:80`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:80)) and must be modelled at 72 px, not 64. See N4.

**The honesty about the unproven fit is correct and should be credited.** §7.4 states plainly that
2 418 px still exceeds 1 920 and that roughly one group would collapse, and that a 25 %-low model gives
~1 810 px. D2 escalates the acceptance criterion rather than asserting a fit. This is exactly the right
handling and is the strongest part of the plan.

### 2.6 Tests and gates

- Every test named in §4.6, §9.1 and §9.2 exists, at the cited line or within one line of it. Verified:
  `Ribbon_declares_getEnabled_on_exactly_the_gated_controls` ([`:375`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:375)),
  `The_custom_style_selector_lives_in_the_style_group` ([`:96`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:96)),
  `The_sheet_group_puts_the_fix_and_refresh_splits_beside_one_stacked_column` ([`:150`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:150)),
  `Ribbon_ids_are_unique_across_the_whole_tab` ([`:560`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:560)),
  `Undo_paste_is_gated_by_its_session_getter` ([`:531`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:531)),
  `Every_actionable_control_carries_a_unique_keytip_and_accessible_description`
  ([`Callbacks.cs:353`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.Callbacks.cs:353)),
  `The_export_group_carries_the_actions_and_no_width_input`
  ([`Callbacks.cs:555`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.Callbacks.cs:555)),
  `AddRowRibbonTests.Ribbon_declares_the_data_group_controls` ([`:21`](../tests/GanttCreator.AddIn.Tests/AddRowRibbonTests.cs:21)),
  `CollapseGroupsRibbonTests.The_outline_group_sits_between_data_and_labels`
  ([`:54`](../tests/GanttCreator.AddIn.Tests/CollapseGroupsRibbonTests.cs:54)), plus the three chart tests.
- `verify-quick.ps1`, `verify.ps1`, `verify-office.ps1`, `check-ribbon-glyphs.ps1` and
  `check-ribbon-icons.ps1` all exist. `verify-quick.ps1` does run both ribbon checks
  ([`verify-quick.ps1:106`](../scripts/verify-quick.ps1:106), [`:115`](../scripts/verify-quick.ps1:115)).
- The plan names the right three gates and correctly separates what only a live Excel host can confirm
  (§9.5). That list is accurate.

### 2.7 Documentation drift the plan reports

Both claims are real, not invented:

- [`docs/REPO-MAP.md:178`](../docs/REPO-MAP.md:178): "the tab is nine subject-named groups (Get started,
  Data, Outline, Labels, Style, Chart, Size, Sheet, Diagnostics)". ✅
- [`docs/02-ARCHITECTURE.md:286-290`](../docs/02-ARCHITECTURE.md:286) still lists a **Selected Entity**
  group that does not exist in the XML. ✅

### 2.8 Retention proof

**The retention proof holds.** The 73-id set is exactly the 73 command-bearing controls in the file, and
every merge keeps every one of them:

- Columns: 7 ids survive, moved into Data.
- Style: 2 command ids survive; `lblCustomStyle` survives.
- Size: 4 command ids survive; 6 labelControls survive.
- Undo paste, Send to PowerPoint and Open log survive as menu rows with the same ids, gates and keytips.

What does **not** yet hold is the mechanism that will enforce it, because step 0 asserts the wrong count
(B1).

---

## 3. Blocking findings

### B1. Step 0's retention test asserts 50 `onAction` names; the shipped XML has 46

**Location:** plan §8 step 0 ("record the 73 command-bearing ids, 50 `onAction` names ... The test passes
against the current XML"), repeating at §9.3 assertion 2 ("the 50 callback names") and §2.1 F5.

**Evidence:** measured over [`Ribbon.xml`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:1):
69 `onAction` attributes, **46 distinct** names. Separately, 4 `onChange` attributes with 4 distinct names
that appear nowhere as an `onAction`. 46 + 4 = 50 — the plan has added the `onChange` names to an
`onAction` count and then called the total `onAction`.

**Consequence if implemented as written:** the very first commit of the change ships a red test, because
the new contract test cannot find 50 distinct `onAction` names in a document that has 46. The retention
proof then rests on a test that does not pass, which is worse than no test.

**Required correction:** state 46 distinct `onAction` names. If the intent was to pin every command
callback, say "50 distinct `on*` command callbacks (46 `onAction` + 4 `onChange`)" and record the two sets
separately in the test, because Excel binds them by different attribute names.

---

### B2. Open log is placed behind a disabled primary, and the plan's own compliance rests on an unknown

**Location:** plan §5.3 Diagnostics ("`spbDiagnostics` deliberately carries **no** `getEnabled`"), §2.2 I5,
§2.3 U3, §10.2 R3.

**Evidence:**

- ADR-0058 ([`0058:48-50`](../docs/adr/0058-ribbon-tab-context-and-active-sheet-gating.md:48)): "**Recovery
  commands are exempt.** Initialise sheet, Repair, Validate, Diagnostics and Open log are never gated on the
  active sheet. This is ADR-0056's own rule: a recovery action must never be hidden behind the state it
  recovers from."
- The gates differ: `RibbonControlIds.Diagnostics => HasActiveWorkbook` and
  `RibbonControlIds.OpenLog => LogAvailable`
  ([`RibbonState.cs:265-266`](../src/GanttCreator.AddIn/RibbonState.cs:265)). So there are real states where
  the primary is grey and the menu row is live — including a window with no workbook, which is precisely
  when a user looks for the log.
- The plan says U3 ("Whether a disabled splitButton primary still opens its menu in Excel") is **unknown**,
  then states in §5.3 "the live check in §9 confirms a disabled primary still opens the menu" — it asserts
  the outcome before measuring it.
- Helpfully, the repository already recorded the answer for the container case:
  [`RibbonState.cs:291-294`](../src/GanttCreator.AddIn/RibbonState.cs:291) — "Without the container id the
  table falls through to its fail-open default and the arrow stays live beside a disabled primary". That is
  the owner report of 2026-12-02. The plan is probably right, but it is right by accident, not by evidence.

**Consequence if implemented as written:** if the arrow is suppressed when the primary is disabled, the only
route to the log file disappears in exactly the state the recovery surface exists for. That is the failure
ADR-0058's exemption was written to prevent.

**Required correction:** remove the dependency on an unverified host behaviour. Gate the container on the
disjunction of the two child gates, which needs one arm and no new getter:

```csharp
// RibbonStateService.State.cs, in the existing switch at State.cs:1084
RibbonControlIds.DiagnosticsSplit =>
    _state.HasActiveWorkbook || _state.LogAvailable,
```

Behaviour change: none for either child. `btnDiagnostics` is still enabled exactly on `HasActiveWorkbook`
and `btnOpenLog` exactly on `LogAvailable`; only the arrow's own state changes, and it changes from
"always live" to "live whenever either command is meaningful". If the host does suppress a disabled
primary's menu, this makes the plan correct rather than lucky.

---

### B3. The plan nests `box` inside `box` and never proves it is legal

**Location:** plan §5.3 Format (`boxCustomStyle` inside `boxFormatColumn`) and §5.3 Chart
(`boxPlotStart`/`boxPlotFinish`/`boxPlotTimeScale` inside `boxChartDates`;
`boxSizePreset`/`boxMargin`/`boxPlotDimensions` inside `boxChartSize`).

**Evidence:** all 13 boxes in the shipped document are direct children of a `group` — every one at
[`Ribbon.xml:92,99,103,137,141,152,167,175,181,206,220,236,258`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:92).
No nested box ships anywhere, so the repository proves nothing about this construct. The plan's
verification table (§2.1 F22-F25) covers `menuSeparator`, `splitButton` children, and `size`; it does not
cover box nesting. §2.3 U1-U6 have no entry for it. §9.5 concedes the failure mode: "any RibbonX schema
violation fails the load, not the offline tests."

**Consequence if implemented as written:** if `box` is not a legal child of `box`, Excel refuses the whole
custom UI and the entire Gantt Creator tab disappears. Not a merged group degraded — the whole surface.
This construct carries the larger part of the claimed width saving: Chart 1 246 → 524 px, Format 564 → 488.

**Required correction:** prove it before step 5 and step 6. Either (a) confirm against the `CT_Box`
definition or the Open XML SDK `Box` child collection and record the citation in §2.1, or (b) drop the
nesting and put `boxPlotStart`, `boxPlotFinish`, `boxPlotTimeScale`, `boxSizePreset`, `boxMargin` and
`boxPlotDimensions` back as direct children of `grpPlotArea`, and `btnChartTitle`, `btnThemeSettings` and a
horizontal `boxCustomStyle` as direct children of `grpLabels`. Option (b) costs width: the Chart group
returns to roughly 200+200+160+160+240+190+72 = 1 222 px and the whole −31 % claim collapses to roughly
−8 %, which is the same conclusion as D1 option (b). That is why this is blocking and not cosmetic: the
plan's headline number depends on an unverified construct.

---

### B4. The ordered gated-control pin does not change, and the plan tells the implementer to change it

**Location:** plan §4.6 row for `Ribbon_declares_getEnabled_on_exactly_the_gated_controls`
("**Yes** — order changes when Columns moves into Data and Size moves into Chart"), §8 step 1 ("update the
ordered gated-control list"), §9.1 first row.

**Evidence:** the pin does not read document order. It concatenates element types:

```csharp
var gatedIds = doc.Descendants(ns + "button")
    .Concat(doc.Descendants(ns + "toggleButton"))
    .Concat(doc.Descendants(ns + "dropDown"))
    .Concat(doc.Descendants(ns + "menu"))
    .Concat(doc.Descendants(ns + "editBox"))
```

[`GanttRibbonXmlTests.cs:408-417`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:408), and the
test says so itself at [`510-512`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:510): "the query
groups by element type rather than by document order".

Apply the plan's own merges to that query:

- The only gated control in the Columns group is `spbColumnVisibility`, a `splitButton`. A `splitButton`
  is not selected. **Zero entries change.**
- `ddnSize` and `ddnMargin` are already 5th and 6th among dropDowns, before and after the Chart merge.
  `ddnCustomStyle` stays 3rd among dropDowns. **Zero entries change.**
- `btnChartTitle` already precedes `btnThemeSettings` among buttons. **Zero entries change.**
- `btnUndoPaste` is filtered out of the query entirely by
  [`GetUndoPasteEnabled` at `:415`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:415).

**Consequence if implemented as written:** the implementer rewrites a pinned contract list that must stay
byte-identical, the rewritten list fails, and the failing test looks like a product defect rather than a
plan error. Step 1's listed proof ("update the ordered gated-control list") provably cannot succeed.

**Required correction:** mark that row "No change" and delete the §9.1 entry. If a split container's gate
is worth pinning — and per B5 below it is — add it as a **new** assertion over `splitButton` elements
rather than editing the existing one.

---

### B5. No work item exists, and the plan does not create one

**Location:** plan §8 step 8 ("the work item/ADR record"), whole document — no work item id anywhere.

**Evidence:** `docs/work-items/` contains no ribbon-reshape item (the ribbon items are R1.2, R1.5, R5.2,
R5.9, R5.16, R5.16a, R5.16b, R5.19, R8.9b — all earlier work). `docs/03-ROADMAP.md` has no row for this
change. The index skill's mandatory workflow says: "Name the work item in `docs/work-items/`. If it does not
exist, stop and ask." [`docs/05-GIT-QUALITY.md:18`](../docs/05-GIT-QUALITY.md:18) treats work items and
STATUS as control records.

**Consequence if implemented as written:** the change cannot be started under this repository's own
protocol, and there is nowhere to record the D1-D5 rulings that the whole plan is conditional on. Six
months later, the reason "Format" exists instead of Labels and Style will exist only in a plan document.

**Required correction:** raise the work item before step 0 and record D1-D5 in it as the acceptance
criteria. This is the cheapest blocking item to fix and unblocks the other four.

---

## 4. Non-blocking findings

### N1. F3's "135 id-bearing elements" is only true if `item` ids are excluded

13 `<item>` elements carry ids ([`Ribbon.xml:184-187`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:184),
[`213-217`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:213),
[`223-226`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:223)). Total id-bearing = **148**.
This matters because ids are global across the custom UI and a collision once broke a live load with
"The ID 'Custom' is duplicated"
([`GanttRibbonXmlTests.cs:552-557`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:552)).
The plan's eight new ids (`spbCopySend`, `spbDiagnostics`, `mnuCopySend`, `mnuDiagnostics`, `sepPasteUndo`,
`boxFormatColumn`, `boxChartDates`, `boxChartSize`) collide with nothing, so the design is safe; the wording
is not. **Fix:** say "135 structural ids plus 13 `item` ids", and make the new reachability test walk every
`id` attribute, not the 73-set only.

### N2. F8 claims a safety net that does not exist

F8 says "a control added to the XML must be added [to `RibbonControlIds`] or the contract test fails"
([`RibbonControlIds.cs:14`](../src/GanttCreator.AddIn/RibbonControlIds.cs:14),
[`:389`](../src/GanttCreator.AddIn/RibbonControlIds.cs:389)). There is no such test. The pins name
constants explicitly; nothing enumerates the XML against `RibbonControlIds`. A missed constant is silently
unpinned — which is what §9.3's new assertions are for. **Fix:** drop the safety-net claim, or add the
exhaustiveness assertion in step 0 and say that is what closes the gap.

### N3. The stated width rule contradicts the plan's own arithmetic

§7.1 says "a box's width is the sum of its children's widths". The tables use the **widest child** for
vertical boxes: Style before is `168 + 12 = 180` although `boxCustomStyle` is vertical with three children
([`Ribbon.xml:152`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:152)); Sheet is
`72 + 100 + 64 + 12` although `boxSheetStack` is vertical with four
([`Ribbon.xml:258`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:258)). The totals reproduce, so no
conclusion changes. **Fix:** state the rule as "horizontal box = sum, vertical box = widest child".

### N4. `btnRemove` is modelled as a small button

[`Ribbon.xml:80`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:80) carries `size="large"`, and §7.1
defines large as 72 px. Data should be **444** before and **452** after, not 436 and 444. The error is 8 px
on both sides, so the −1 096 delta and the −31 % are unaffected. **Fix:** correct the two rows.

### N5. The columns recovery control is moved to sit after the destructive one

§5.3 makes `spbColumnVisibility` the last child of Data, immediately after `btnRemove`. That contradicts the
guidance the plan itself quotes in §3.5 ("Avoid placing destructive commands next to frequently used ones")
and it did not stop §5.5 from rejecting a split around `btnRemove` on the same grounds. ADR-0065 D3 calls
this control "the recovery path when the table is invisible"
([`0065:61-62`](../docs/adr/0065-zero-visible-columns.md:61)). §6.3 says "same split, same menu, same one
click", which is true and also beside the point: it is now the sixth control in the widest group instead of
the only control in its own group. **Fix:** put `spbColumnVisibility` before `btnRemove`, or state the
placement cost in §6.3 and let D1 own it.

### N6. D3 cites an ADR clause that says something else, and hides the real cost

D3 says "ADR-0058's principle for recovery commands" keeps recovery "one click away". ADR-0058's recovery
clause is about **active-sheet gating**, not click depth
([`0058:48-50`](../docs/adr/0058-ribbon-tab-context-and-active-sheet-gating.md:48)). The real cost of
demoting Undo paste is that `GetUndoPasteEnabled` is the only visible signal that a paste can still be
undone; inside a closed menu, that signal is invisible until the user goes looking. **Fix:** replace the
ADR citation with the actual argument, so D3 asks the right question.

### N7. `spbCopySend` hides a headline command behind a primary that names a different command

The menu will contain exactly one item, permanently. Once the arrow is closed, nothing on the ribbon says
"Send to PowerPoint": the only visible label is "Copy editable". With today's two large buttons, both
labels are visible. D4 calls this "one click deeper", which understates it — it is invisible until the
arrow is opened, under a label that names a different command. Compare `spbExportPng`, whose primary label
is projected (`GetExportPngLabel`) and therefore states the current target. **Fix:** either state the
visibility loss in D4's own words, or give `btnCopyEditable` a projected label while it is a split primary.
This is the demotion most likely to disappoint the user's "more intuitive" requirement.

### N8. The gate vocabulary in §4.2 does not cover the gates the tables use

§4.2 defines `W`, `W+S+G`, `READY+G` and `—`. But §4.3 uses `LogAvailable` for `btnOpenLog`, `!auto` for
the plot-date edit boxes and calendar buttons, `GetMarginEnabled`, `GetMarginCmEnabled`,
`GetSizeWidthCmEnabled` and `GetUndoPasteEnabled`. Reading the tables, a reviewer cannot tell which of those
are snapshot facts and which are service-level deductions. **Fix:** add the missing tokens, or mark them
"dedicated getter".

### N9. Pre-existing: two gated split containers are not in the truth table

**Pre-existing, surfaced by this change.** `spbRefresh`
([`Ribbon.xml:248`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:248)) and `spbFix`
([`Ribbon.xml:279`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:279)) both declare
`getEnabled="GetEnabled"`, but neither `"spbRefresh"` nor `"spbFix"` appears in
[`RibbonState.IsEnabled`](../src/GanttCreator.AddIn/RibbonState.cs:259) or in
[`RibbonStateService.GetEnabled`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:1084), which only
adds the three toggles before delegating. Both therefore fall through to `_ => true`
([`RibbonState.cs:412`](../src/GanttCreator.AddIn/RibbonState.cs:412)) and their arrows stay live beside a
disabled primary — the exact defect the code comment at
[`RibbonState.cs:291-294`](../src/GanttCreator.AddIn/RibbonState.cs:291) says was fixed. §5.4 calls both
"unchanged — correct as is", which is not true of the container gate.

It matters here because §9.3 assertion 4 says "new split containers are excluded because they are not
commands". A gate-retention map that skips every `splitButton` cannot catch this class of defect, including
the one the plan introduces at step 3. **Fix:** include split containers in the gate-retention map, and
either add the two missing arms or record them as a named follow-up. Do not let the new test enshrine the
gap.

### N10. Step 8 omits `docs/STATUS.md`

`AGENTS.md` requires `docs/STATUS.md` to be updated after editing, and the plan correctly keeps the file out
of its own scope (§11). But the implementer's step list never mentions it. **Fix:** add it to step 8.

### N11. Re-anchoring the PlotSize test must also drop its label assertion

[`GanttRibbonChartTests.cs:134`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:134) asserts
`Assert.Equal("Size", group label)`. Re-anchored to `grpPlotArea`, the label is "Chart". §9.1 says "all
control assertions stay", which is silent on this one. **Fix:** name it.

### N12. Three small citation errors that a reader will trip over

- §4.1 cites [`RibbonControlIds.cs:389`](../src/GanttCreator.AddIn/RibbonControlIds.cs:389) for "every group
  id"; line 389 is the tab-id constant. The group ids are at lines 392-461.
- F18 cites [`check-ribbon-glyphs.ps1:236`](../scripts/check-ribbon-glyphs.ps1:236) for the XML↔catalogue
  agreement; line 236 is the `imageMso` check. The agreement loop is lines 241-289. The conclusion ("no
  change needed") is correct — I verified the checker keys only on `getImage="GetGlyph"` and on catalogue
  entries being used, so new containers with no glyph break nothing.
- F6 says "Group enablement is `RibbonState.IsEnabled`". Groups use `IsVisible`
  ([`RibbonState.cs:427`](../src/GanttCreator.AddIn/RibbonState.cs:427)); `IsEnabled` is control enablement.

**One naming consequence worth a line:** `RibbonControlIds.LabelsGroup` will name a group labelled "Format".
Renaming the constant is compile-time only and changes no behaviour; leaving it means the next reader has to
learn that "Labels" means "Format".

---

## 5. Disagreements with the plan's Microsoft-guidance interpretation

I could not open the cited Microsoft pages in this session, so these are disagreements about how the plan
**applies** guidance it has already quoted, not about what the pages say.

1. **Split-button menus are for variations of one command (§3.3, §5.4).** The plan puts Undo paste — the
   inverse of Paste — into the Paste menu, and calls it "a variant of that action". Excel itself keeps Undo
   out of the Paste control. The guidance the plan quotes ("consolidate variations of a command while
   keeping the most frequent variation direct") does not cover an inverse action. D3 is the right place to
   settle it; the justification in §5.4 is not.

2. **"Avoid placing destructive commands next to frequently used ones" (§3.5) is applied to reject a split
   around `btnRemove` (§5.5) and then broken by the plan's own Data layout (§5.3).** A rule that only binds
   the alternatives is not a rule. Either move `spbColumnVisibility` before `btnRemove` or say the guidance
   is being weighed and overruled here.

3. **"Do not scale a single-button group to a pop-up icon" (§3.1) sits oddly beside Diagnostics gaining a
   large split for one menu row.** The plan's argument (open log is a supporting detail) is reasonable, but
   it is the same shape as the rejected `btnInitialiseSheet` split. The distinguishing factor should be
   stated: Initialise has one command and nothing behind it; Diagnostics has two independent gates. It
   almost does, in §5.3 — moving that sentence into §5.4 would make the table consistent on its own.

4. **The six-groups-per-tab recommendation (§3.1) is met by counting.** §7.4 counts six "work groups" and
   excludes two mode-only groups. That is honest and I accept it, but it should not then be reported as
   meeting the recommendation: eight groups are visible at once in `Ready`. Say "exceeds the recommended
   six by two, deliberately, because ADR-0056's mode rules forbid merging them" — which the plan nearly
   does, and which is the stronger claim.

One thing I want to record in the plan's favour: §3.6 on image sizes and §3.4 on callback arity are both
accurate against this repository's own schema (`RibbonCallbackSignatureTests` pins exactly the arities
listed). The guidance summary is not padded.

---

## 6. Human decisions: answered and still open

| # | Decision | Status | Reviewer's view |
|---|---|---|---|
| D1 | Do the merges supersede the 2026-11-17 / 2026-12-02 layout rulings? | **Open, correctly escalated** | The gating decision. It decides whether the change is a reshape or a redesign. Options (a)/(b)/(c) are the right three. My own view: option (a) is only defensible once B3 is settled, because option (b) is what B3's fallback produces |
| D2 | Is "fits without overflow" a blocking acceptance criterion? | **Open, correctly escalated** | The plan is honest that 2 418 > 1 920 under its own model. Do not let an answer of "yes" be met by asserting a fit; it forces D5 |
| D3 | May Undo paste leave the top level? | **Open, correctly escalated** | Correctly raised; the citation needs replacing (N6) |
| D4 | May Send to PowerPoint be demoted under Copy editable? | **Open, correctly escalated** | Correctly raised; the cost is understated (N7) |
| D5 | Second tab as the guaranteed-fit alternative | **Open, correctly escalated** | Correctly identified as breaking an ADR-0058 behaviour and the single-tab pin. Correctly out of scope |
| — | **Work item and acceptance record** | **Not raised — missing** | See B5 |

Nothing else was quietly decided. I specifically checked the four categories the brief named: no workbook
schema change, no export-fidelity change, no new dependency, no gating or visibility predicate change, and
no first-run behaviour change. The merges are layout only. The three group-id deletions are covered by D1.

---

## 7. Implementer self-verification checklist

Before claiming any step complete, confirm each line. Every item is checkable offline except the last.

- [ ] A work item exists and names D1-D5 as its acceptance criteria (B5).
- [ ] The new retention test asserts **46** distinct `onAction` names and **4** `onChange` names, not 50 (B1).
- [ ] The retention/reachability test walks every `id` attribute in the document, including the 13 `item` ids (N1).
- [ ] The gate-retention map includes `splitButton` containers as well as the 73 commands (N9, B4).
- [ ] `Ribbon_declares_getEnabled_on_exactly_the_gated_controls` is **unchanged** by every step (B4).
- [ ] `spbDiagnostics` carries a container gate, or U3 has been measured and recorded (B2).
- [ ] Nested `box` is either proven against the schema or removed (B3).
- [ ] Every step ends with a document that parses and every callback resolves — `dotnet build` plus the
      ribbon XML tests are the minimum evidence for each commit.
- [ ] `AddRowRibbonTests` expects five splits with `spbColumnVisibility` last; `Chart_group_declares_
      start_finish_and_scale_rows`, `Chart_group_declares_the_time_scale_dropdown` and
      `PlotSize_group_declares_dimensions_presets_and_margin` are rewritten, including its label assertion (N11).
- [ ] `The_custom_style_selector_lives_in_the_style_group` is renamed and asserts `boxFormatColumn` children
      in order, and that `grpStyleTheme` is gone.
- [ ] `docs/STATUS.md`, `docs/REPO-MAP.md:178` and `docs/02-ARCHITECTURE.md:286-290` are updated (N10).
- [ ] No command id, callback name, gate value or keytip changed: diff the 73-id set and the 50-name
      `on*` set before and after (the retention proof).
- [ ] `verify-quick.ps1` observed green, then `verify.ps1` on a clean tree, then `verify-office.ps1` on a
      human host for §9.5's six items — and report each as `Not run` with a reason if it was not run.

---

## 8. What I did not check

- The Microsoft documentation pages the plan cites (tool unavailable in this session).
- Live Excel rendering: group height, box nesting, and whether a disabled primary suppresses its arrow.
- The `RibbonGlyphAssets` / `RibbonGlyphCatalog.g.cs` mapping beyond confirming the checker's key.
- `scripts/verify-office.ps1`'s contents; only its existence and its role in the gate sequence.
- Whether `docs/08-TEST-CHECKLIST.md` needs a new section for a geometry-only ribbon change.

---

NEXT: architect mode resolves B1-B5 and N5-N7 in the plan, then this mode re-reviews. The four
non-blocking citation errors (N1-N4, N8, N12) can be fixed in the same pass at no cost.
