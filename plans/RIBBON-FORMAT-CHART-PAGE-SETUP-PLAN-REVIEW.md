# Ribbon Format, Chart and Page setup — plan review (R5.27 increment 3)

VERDICT: **Request changes**
SCOPE: [`plans/RIBBON-FORMAT-CHART-PAGE-SETUP-PLAN.md`](RIBBON-FORMAT-CHART-PAGE-SETUP-PLAN.md) (all 16 sections), the Increment 3 append to [`docs/work-items/R5.27-ribbon-layout-reshape.md`](../docs/work-items/R5.27-ribbon-layout-reshape.md:244), and the shipped artefacts they touch: [`Ribbon.xml`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml), [`RibbonControlIds.cs`](../src/GanttCreator.AddIn/RibbonControlIds.cs), [`RibbonState.cs`](../src/GanttCreator.AddIn/RibbonState.cs), [`GanttRibbon.Callbacks.cs`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs), [`RibbonStateService.cs`](../src/GanttCreator.AddIn/RibbonStateService.cs), [`RibbonStateService.State.cs`](../src/GanttCreator.AddIn/RibbonStateService.State.cs), [`ThemeSettingsForm.cs`](../src/GanttCreator.AddIn/ThemeSettingsForm.cs), and the six ribbon test files named in the brief.
COUNTS: **10 blocking, 7 non-blocking**

TOP RISK: The plan tells the owner the split shape must cost **81** command ids, but the repository's own increment-2 record calls a `gallery` inside the menu **"the only shape change that needs no new callback"** — so the owner is being asked to choose between 81 ids and no splits when a **71-id** split shape exists, and that shape is left out of both decision tables.

No build, test, script or Office host was run. No file other than this review was written.

---

## 1. Verdict

**Request changes.** The document is careful, honest about most costs, and right about the four deliverables in outline. It is not safe to start because:

- two of its cost claims are wrong, and both feed the owner's decision (the `gallery` option is omitted; `toggleButton` rows are called necessary when the shipped Columns menu proves otherwise);
- one cost claim is self-imposed and presented as schema-forced (`ddnSize`/`ddnMargin` must retire);
- the form's one-shot write omits the re-measure, the repaint and the restore-on-refusal that every existing layout setter performs, and it maps `Custom` through a lookup that returns null;
- the ordered steps contain an intermediate state that cannot be green (wrong baselines, and two `button` rows with no handler until the next step);
- five affected test facts are not named, one of which is the guard for a live owner-reported defect;
- the revert leaves [`docs/REPO-MAP.md`](../docs/REPO-MAP.md:371) describing controls the same step deletes.

The headline arithmetic (73 → 81, 46 → 47, 4 → 2, 85 → 94, 12 → 13) is **correct**. Section 6 shows the recomputation.

---

## 2. Verified facts

### 2.1 What the plan gets right

| # | Claim | Verified against |
|---|---|---|
| V1 | D-A restores the exact pre-increment-2 row: `labelControl`, `editBox`, icon-only `button` (`showLabel="false"`), `checkBox` labelled `Auto`. | [`Ribbon.xml:196-225`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:196) is the split form; the pre-form is quoted by the plan at §4.1 from [`RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:64`](RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:64) and matches the increment record at [`R5.27-ribbon-layout-reshape.md:195-198`](../docs/work-items/R5.27-ribbon-layout-reshape.md:195). |
| V2 | The revert deletes only the two container clauses in the truth table. | The pickers, boxes and `Auto` boxes already carry the pre-increment-2 arms: [`RibbonState.cs:378-394`](../src/GanttCreator.AddIn/RibbonState.cs:378). |
| V3 | A split needs a non-empty menu. | The repository's own pin requires exactly one primary, exactly one menu and a non-empty menu: [`RibbonLayoutContractTests.cs:492-497`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:492). |
| V4 | A `dropDown` cannot be a menu child. | The repository pins it: [`RibbonLayoutContractTests.cs:503-516`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:503). |
| V5 | The form needs no new settings key. | The five keys exist: `SizePreset` ([`GanttCatalogues.cs:397`](../src/GanttCreator.Core/GanttCatalogues.cs:397)), `Margin` and `MarginCm` ([`:407-408`](../src/GanttCreator.Core/GanttCatalogues.cs:407)), `SizeWidthCm` and `SizeHeightCm` ([`:486-487`](../src/GanttCreator.Core/GanttCatalogues.cs:486)). `SizeHeightCm` is documented as a measurement cache, never an input: [`RibbonState.cs:168-172`](../src/GanttCreator.AddIn/RibbonState.cs:168). |
| V6 | One OK can be one write, because the layout writer is a single private method on the same class. | [`RibbonStateService.State.cs:291-307`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:291) writes the seven layout keys through one `TryWriteSettings`. |
| V7 | A refused layout write already has a sentence and a technical record. | [`RibbonStateService.State.cs:320`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:320), [`:346`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:346), [`:361-362`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:361). |
| V8 | The theme-settings dialog idiom the plan copies is real. | `Func<ThemeEditRequest, bool>?` write seam at [`ThemeSettingsForm.cs:197`](../src/GanttCreator.AddIn/ThemeSettingsForm.cs:197); `protected virtual DialogResult ShowThemeSettingsDialog(ThemeSettingsForm)` at [`RibbonStateService.State.cs:526`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:526). |
| V9 | The width readout needs no new resolver. | `GetPageWidthCm()` returns the preset width in cm ([`RibbonStateService.cs:1621`](../src/GanttCreator.AddIn/RibbonStateService.cs:1621)) and agrees with what `GetSizeWidthCm` shows today ([`:1605-1606`](../src/GanttCreator.AddIn/RibbonStateService.cs:1605)). `FormatDimension` is shared: [`GanttRibbon.Callbacks.cs:1507`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1507). |
| V10 | Retiring `edtMarginCm` loses no user-visible capability. | The margin value is projected by the `lblMargin` caption the plan specifies, and every `labelControl` supports `getLabel` (the shipped `lblPlotHeight` does: [`Ribbon.xml:276`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:276)). A separate read-only `lblPlotMarginCm` would duplicate the caption, so the plan is right that no replacement control is needed. |

### 2.2 Schema checks

The `microsoft-learn` MCP server is named in the repository's tool routing but is **not exposed as a tool in this session**, so no Microsoft page was fetched. I verified the schema claims that the repository can settle, and marked the rest as depending on the plan's citations:

| Claim | Status here |
|---|---|
| A split's primary is `button`/`toggleButton` and the menu is mandatory | **Holds in practice** by the repository pin, not by the XSD: [`RibbonLayoutContractTests.cs:492-497`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:492). The plan's XSD citation (C1) is unverified here. |
| `dropDown`/`editBox` are not menu children | **Verified** by the shipped pin: [`RibbonLayoutContractTests.cs:503-516`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:503). |
| `gallery` **is** a legal menu child | **Verified from the plan's own citation** (§3 C2, the `MenuRegular` child list). This single fact is what falsifies the cost case in §3.2 below. If §3 C2 is wrong, finding B1 falls. |
| `button.onAction` is 1-argument, `toggleButton.onAction` is 2-argument, `dropDown.onAction` is 3-argument | **Verified** by the repository's binding gate: [`RibbonCallbackSignatureTests.cs:70-75`](../tests/GanttCreator.AddIn.Tests/RibbonCallbackSignatureTests.cs:70). |
| `getPressed` visibility only while a menu is open | **Inference.** The plan's I2/C6 reasoning is consistent with the shipped split containers carrying no `getPressed`, and with the increment-2 review's finding that a closed menu cannot project a per-row selection. |
| `getContent`'s return dialect is unspecified (U1) | **Cannot check here.** The plan quotes the documentation and stops. See §3.4 — the deferral is defensible, the *reason given* is not the strongest one. |

### 2.3 Settings-key map for the form

| Field in the plan | Key | Exists | Evidence |
|---|---|---|---|
| Output size | `SizePreset` | yes | [`GanttCatalogues.cs:397`](../src/GanttCreator.Core/GanttCatalogues.cs:397) |
| Custom width (cm) | `SizeWidthCm` | yes | [`GanttCatalogues.cs:486`](../src/GanttCreator.Core/GanttCatalogues.cs:486) |
| Page margin | `Margin` | yes | [`GanttCatalogues.cs:407`](../src/GanttCreator.Core/GanttCatalogues.cs:407) |
| Custom margin (cm) | `MarginCm` | yes | [`GanttCatalogues.cs:408`](../src/GanttCreator.Core/GanttCatalogues.cs:408) |
| Measured height (read-only) | `SizeHeightCm` | yes, cache | [`GanttCatalogues.cs:487`](../src/GanttCreator.Core/GanttCatalogues.cs:487); never an input per [`RibbonState.cs:168-172`](../src/GanttCreator.AddIn/RibbonState.cs:168) |

No new key is smuggled. The four-field set is the honest set for *page geometry*; see N5 for the keys that exist and are deliberately not in the form.

---

## 3. Falsification attempts

### 3.1 The `button`-with-tick alternative — **falsifies the plan's I3**

The plan's I3 says:

> "Neither `button` nor `toggleButton` menu rows can use the existing 3-argument `OnSizeChange`/`OnMarginChange`, so the split shape necessarily retires both callback names and adds **2-argument row handlers**."

The first clause is true. The conclusion is false. The shipped Columns menu expresses per-row selection with **`button` rows** that project a tick or a dash through `getImage`:

- rows: [`Ribbon.xml:109-114`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:109) — `getImage="GetColumnVisibilityImage"`, `getLabel="GetColumnVisibilityLabel"`, `onAction="OnColumnVisibilityToggle"`;
- handler arity: [`GanttRibbon.Callbacks.cs:850-851`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:850) — one argument;
- the projection: [`RibbonStateService.State.cs:1476-1499`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:1476) — a 16 px tick/dash plus a "`(shown)`/`(hidden)`" label, both keyed by `control.Id`.

Consequences if the plan adopts this shape for the preset rows:
- the row handlers stay **1-argument**, so `OnSizeRowClick`/`OnMarginRowClick` are the same arity as the already-planned `OnPageSetupClick`;
- `GetSizeRowPressed`/`GetMarginRowPressed` become `GetSizeRowImage`/`GetMarginRowImage` — same count, still 1-argument;
- **U2 disappears**: the plan's open question "does Excel re-query `getPressed` when the menu opens" is replaced by "does Excel re-query `getImage`", which the shipped Columns menu already depends on and which is repainted on every click;
- R1, the plan's own highest risk ("toggleButton rows … are a shape this repository has not shipped inside these two menus"), is removed.

The plan mentions the `button` pattern nowhere. It is not a taste preference: the repository has one shipped selection-in-a-menu idiom, and it is this one. `toggleButton` rows are also shipped (duration, [`Ribbon.xml:285-286`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:285)), so the plan is not *inventing* a shape — but calling the 2-argument handler necessary is a wrong constraint, and it makes the plan accept a requery unknown it need not accept.

### 3.2 The `gallery`-in-menu alternative — **falsifies "81 is the cost"**

The plan's §5.2 calls the `dynamicMenu` "the only literal match". The repository's increment-2 record already analysed a different, fully-documented construct:

> "**C1 — `ddnSize` as a `gallery` (callback-neutral, no consolidation).** … the five ids stay `item` ids; `OnSizeChange`/`GetSize` work unchanged because a gallery `onAction` has the drop-down's three-argument shape … it is the only shape change that needs **no new callback**."
> — [`RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:232-238`](RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:232)

The plan's own §3 C2 lists `gallery` as a legal `MenuRegular` child. Combining the two facts gives a shape the plan never evaluates:

```xml
<!-- NOT A RECOMMENDATION YET — the option the plan omits. -->
<splitButton id="spbSize" size="large" getEnabled="GetEnabled">
  <button id="btnSizeSetup" ... onAction="OnPageSetupClick"/>
  <menu id="mnuSize">
    <gallery id="SizeGallery" getSelectedItemIndex="GetSize" onAction="OnSizeChange">
      <item id="A4Portrait" label="A4 (portrait)"/>
      ... the four presets and SizeCustom ...
    </gallery>
  </menu>
</splitButton>
```

What that shape costs and saves:

| | `toggleButton` rows (plan) | `gallery` in the menu (omitted) |
|---|---|---|
| Command ids | 73 → 81 | 73 → 71 |
| New `onAction` names | +3 | +1 (`OnPageSetupClick` only) |
| New `getPressed` getters | +2 | 0 (`GetSize`/`GetMargin` kept) |
| Closed-state value | needs a new caption getter | needs the same caption getter |
| Schema | proven menu child, unproven row shape in these menus (plan R1) | proven menu child, unproven control type in this repo |
| Closed-state requery unknown | `getPressed` (U2) | none — the caption carries the state |
| Mechanical cost | pin rewrite | `CommandElements`, the ordered pin, and the signature rules must add `gallery`, or the 73-id pin silently drops an id (exactly the warning at [`RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:348`](RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:348)) |

So the plan's headline — "the cost is larger than the brief states … 73 → 81, not 73 → 71" (§1) — is true only of the row shape it chose. The owner asked for "size become a split menu", not "rows". D3-2 offers (a) 81 ids and (b) no splits; the honest table has a third row: **(c) splits with gallery menus, 71 ids, existing callbacks, one unshipped control type.** That changes the decision.

The same construct answers D-B, with a caveat that favours the plan's recommendation: a gallery of style keys *inside* the theme split's menu would hide the assigned style while the menu is closed, whereas today's `ddnCustomStyle` face shows it ([`Ribbon.xml:161`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:161)). So option (i) may still be the right answer for the custom style — but for *that* reason, not because the literal reading is impossible.

### 3.3 Could `ddnSize`/`ddnMargin` coexist with the splits?

The plan says the dropdowns "retire" because "the schema cannot host a `dropDown` in a menu" (§10.3). That is a non-sequitur: not being able to nest a control inside a menu does not force deleting a sibling control.

Three coexistence shapes are possible:
1. split primary opens the form, split menu holds presets, **and** the dropdown stays;
2. the dropdown stays and the split's menu is a gallery (3.2);
3. the split replaces the dropdown (the plan).

Shape 1 is **worse** than the plan: it is two paths to one setting (the objection the plan itself uses against keeping the edit boxes, D3-4 option b), it duplicates the current value twice, and it grows the widest row. Shape 2 is **better** than the plan on contract cost, for the closed-state reason analysed above. So the plan's *conclusion* to retire the dropdowns is defensible; its *stated cause* is wrong, and the wrong cause hides shape 2.

### 3.4 The `dynamicMenu` deferral — honest, but not for the stated reason

The deferral itself is correct under the repository's evidence rules: a construct whose contract cannot be checked must not be designed in, and a malformed `getContent` fails inside Excel, outside every gate. That is the right call.

It is **not** the best answer to "if possible", because `dynamicMenu` is not the only documented path. `gallery` is documented in the plan's own citations, keeps every callback, and costs 71 ids. The plan's §6.3 dismisses the gallery in one sentence ("`gallery` has never shipped in this repository … and the brief asks for rows") without costing it. That is a convenience, not a finding.

### 3.5 Could the form be cheaper?

Yes, and the plan partly shows it: D3-2(b) already describes the 71-id variant. The cheapest honest version of the owner's brief is:

1. D-A revert (free);
2. D-B two columns, split deferred (or shipped with the duplicate row, if the owner wants the arrow now);
3. D-C splits with **gallery** menus (71 ids, no new row callbacks);
4. D-D form + read-only labels (2 ids retired).

That is one new callback (`OnPageSetupClick`), one new command id (`btnSizeSetup`/`btnMarginSetup`), and two retirements. The plan's 81/47/13 is a heavier path to the same user-visible result.

---

## 4. Blocking findings

### B1. The `gallery` option is missing; "the only literal match" is false (P0, false claim + incomplete decision)

**Where:** plan §1 row D-C and the "single most important finding" paragraph; §5.2 option (ii); §6.3 "Explicitly not proposed"; §15 D3-1 and D3-2.
**What happens:** the plan tells the owner the split shape costs 81 command ids and that the only literal custom-style menu is a `dynamicMenu`.
**Why it matters:** the plan's own §3 C2 lists `gallery` as a legal menu child, and the repository already recorded that a gallery keeps item ids and the 3-argument callback and "needs **no new callback**" ([`RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:232-238`](RIBBON-FORMAT-CHART-CONSOLIDATION-PLAN.md:232)). The owner is choosing between 81 ids and no splits when 71 ids with splits is available.
**Proof:** the two citations above, plus the shipped split pin that requires the primary/menu shape ([`RibbonLayoutContractTests.cs:492-497`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:492)). The gallery-in-menu legality rests on the plan's §3 C2; if that citation is wrong the finding falls.
**Required correction:** add (c) "split + menu + gallery" to D3-2 and (b′) to D3-1, with its true costs and saves (the table in §3.2). State that for the custom style the gallery costs the closed-state face, which is the real reason to prefer (i).

### B2. "…adds 2-argument row handlers" is contradicted by the shipped Columns menu (P1, wrong constraint)

**Where:** plan I3 (§2.2) and the consequence paragraph at §3 line 109.
**What happens:** the plan presents 2-argument row handlers as forced.
**Why it matters:** the shipped `button`-with-tick rows ([`Ribbon.xml:109-114`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:109), handler at [`GanttRibbon.Callbacks.cs:850`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:850), projection at [`RibbonStateService.State.cs:1476-1499`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:1476)) give 1-argument handlers and remove the plan's own U2/R1 risk.
**Proof:** the three citations above; `RibbonCallbackSignatureTests.cs:70-72` for the arity table.
**Required correction:** choose `button` rows with a tick image, or state why `toggleButton` is preferred despite the requery unknown.

### B3. The theme split's only menu row is the primary's own command (P0, false claim about the row)

**Where:** plan §5.1 (`btnCustomStylesEdit` `onAction="OnThemeSettingsClick"`) and §5.2's sentence "That row is not a peer of the primary".
**What happens:** the row *is* the primary — the same callback as [`btnThemeSettings`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:156) (`onAction="OnThemeSettingsClick"`).
**Why it matters:** +3 ids and +1 gate entry buy no capability, and the split's arrow opens a one-row menu that repeats the button beside it. The owner's "if possible" is answered with a duplicate. D3-1's table also lacks the cheapest option — "two Format columns, no theme split yet" — which appears only in prose at §5.2.
**Proof:** the two `onAction` values above; the plan's own capability table (§9 row 11) admits the menu path is "2 clicks" for a capability that is already 1 click.
**Required correction:** add option (d) "no theme split until the projection is settled" to D3-1, and either give the row a distinct command or record the duplication as an accepted cost.

### B4. The form's apply path would ship stale readouts, a wrong width clamp and a null Custom lookup (P0, lost behaviour)

**Where:** plan §7.1 (field table), §7.2 ("OK validates, then performs one write"), §12.1 (`ApplyPageSetup`).
**What happens:** `ApplyPageSetup` is specified as "validates, mutates `_state` once, calls `TryPersistPlotLayout()` once". That omits four things every existing layout setter does.

| # | Omission | Evidence |
|---|---|---|
| a | **No re-measure.** The width and height readouts come from `MeasurePlot`, refreshed by `WithMeasurement` in every setter. | `SetPreset` [`RibbonStateService.cs:1438-1442`](../src/GanttCreator.AddIn/RibbonStateService.cs:1438); `SetMargin` [`:1379-1383`](../src/GanttCreator.AddIn/RibbonStateService.cs:1379); `SetMarginCm` [`:1410-1414`](../src/GanttCreator.AddIn/RibbonStateService.cs:1410); `SetCustomSizeMode` [`:1466-1470`](../src/GanttCreator.AddIn/RibbonStateService.cs:1466). |
| b | **No repaint.** `TryPersistPlotLayout` never invalidates; each setter calls `Invalidate()`. Without it `GetPlotWidthLabel`, `GetSizeCaptionLabel` and `GetMarginCaptionLabel` keep the pre-OK text. | same four setters. |
| c | **Wrong width band.** The plan says "`CustomSizeCm.ClampWidth` band, same as `SetSizeWidthCm`". `SetSizeWidthCm` uses `max(ClampWidth, max(MinimumCm, workableMinimumFromMeasurement))`. | [`RibbonStateService.cs:1490-1500`](../src/GanttCreator.AddIn/RibbonStateService.cs:1490). |
| d | **No restore on refusal.** The layout setters ignore the write result (`_ = TryPersistPlotLayout()`), so a refused write leaves the *new* in-memory value while the warning says "The previous value has been kept". Only `SetDurationMode` restores. The plan's own test asserts the stored values still show after a refusal, which this would fail. | [`RibbonStateService.cs:1440`](../src/GanttCreator.AddIn/RibbonStateService.cs:1440) vs [`:1193-1207`](../src/GanttCreator.AddIn/RibbonStateService.cs:1193); warning text at [`RibbonStateService.State.cs:362`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:362). |

Also: `SizePresets.ByKey` is fixed-only and returns `null` for `Custom` by design ([`SizePreset.cs:108-113`](../src/GanttCreator.Core/SizePreset.cs:108), [`:148-159`](../src/GanttCreator.Core/SizePreset.cs:148)). The plan's field table maps "four presets + `Custom`" through `ByKey`, so a literal implementation refuses the form's headline option as an unknown key.

**Required correction:** specify `ApplyPageSetup` as: snapshot `_state` → build the preset (`SizePresets.ByKey` for the four; `SizePresets.Custom(CustomSizeCm.FromClampedWidth(clamped))` for Custom, as [`:1464`](../src/GanttCreator.AddIn/RibbonStateService.cs:1464) and [`:1500`](../src/GanttCreator.AddIn/RibbonStateService.cs:1500) do) → apply all fields → one `WithMeasurement(MeasurePlot(...))` → one `TryPersistPlotLayout` → on refusal restore the snapshot and report → `Invalidate()`.

### B5. The `RibbonState` truth-table arms for the new and deleted ids are in no artefact list (P0, silent fail-open)

**Where:** plan §6.3 ("Gating") and §11 (constants). Neither names the `IsEnabled` switch.
**What happens:** unknown ids return `true` — the documented fail-open ([`RibbonState.cs:247-258`](../src/GanttCreator.AddIn/RibbonState.cs:247)). The repository's stated rule is the opposite for splits: "the split container and every row are named so the truth table never disagrees with the document (owner report 2026-12-02)" ([`RibbonState.cs:395-397`](../src/GanttCreator.AddIn/RibbonState.cs:395); the same rule at [`:281-291`](../src/GanttCreator.AddIn/RibbonState.cs:281) and [`:299-311`](../src/GanttCreator.AddIn/RibbonState.cs:299)).
**Why it matters:** without arms, `spbSize`, `btnSizeSetup`, the four size rows, `SizeCustom`, `spbMargin`, `btnMarginSetup`, `Custom` and `btnCustomStylesEdit` are enabled on any sheet; the plan's retargeted no-chart fact fails; and the live-reported defect class returns.
**Proof:** the fail-open default above; the two arms to delete at [`RibbonState.cs:405-411`](../src/GanttCreator.AddIn/RibbonState.cs:405).
**Required correction:** enumerate the arms to delete (`Margin`, `SizeDropdown`) and to add (the nine ids above), in the step that adds or removes each id.

### B6. Two surviving getters call constants the plan deletes, so step 3 does not compile (P0, will not build)

**Where:** plan §6.3 keeps `GetMarginEnabled` for the margin rows; §11 deletes `RibbonControlIds.Margin` and `RibbonControlIds.SizeDropdown`; step 5 keeps the two boxes' getters until then.
**What happens:** `GetMarginEnabled` reads `s.GetEnabled(RibbonControlIds.Margin)` ([`GanttRibbon.Callbacks.cs:1441`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1441)); `GetMarginCmEnabled` reads the same at [`:1419`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1419); `GetSizeWidthCmEnabled` reads `SizeDropdown` at [`:1624`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1624). The constants are declared at [`RibbonControlIds.cs:376`](../src/GanttCreator.AddIn/RibbonControlIds.cs:376) and [`:394`](../src/GanttCreator.AddIn/RibbonControlIds.cs:394).
**Why it matters:** step 3's stated state is "green". It cannot be: either the constants stay (dead code the plan says it removes) or the build breaks.
**Proof:** the four citations above.
**Required correction:** retarget the predicates to the split ids, or replace the id lookup with a typed shared predicate, and say so in step 3.

### B7. Step 3's baselines are impossible and its `Custom` rows have no handler (P0, arithmetic + will not load)

**Where:** plan §13 step 3 and step 5.
**What happens:** step 3 claims "baselines: 73 → 81, `onAction` 47, gate map 94, splits 13" while `edtSizeWidthCm` and `edtMarginCm` still ship (they retire in step 5), and while `OnPageSetupClick` is introduced only in step 4.

The recomputation (Section 6.4) gives, after step 3: **83 command ids, 46 `onAction` (or 47 if a third handler is named), 96 gate-map entries, 13 splits.** The plan's step 5 also claims "71 ids", which contradicts its own 81.

Separately, step 3 makes `SizeCustom` and `Custom` **`button`** rows, but the only new handlers in that step are the 2-argument row handlers; a `button` needs a 1-argument `onAction` ([`RibbonCallbackSignatureTests.cs:70`](../tests/GanttCreator.AddIn.Tests/RibbonCallbackSignatureTests.cs:70)). `OnPageSetupClick` — the only 1-argument handler that could serve them — arrives in step 4. So step 3 leaves two actionable rows with no valid callback.
**Why it matters:** the plan's own rule is "each step leaves a loadable document and a green suite". Step 3 does not.
**Proof:** the arithmetic in §6.4 and the signature rule above.
**Required correction:** restate step 3's baselines, and either add the 1-argument handler in step 3 (with a temporary body that enters custom mode) or keep the `Custom` rows as `toggleButton`s until step 4.

### B8. Five affected test facts are not named, one of which guards a live defect (P0, undocumented test loss)

**Where:** plan §10.2 (the "facts that move" table).
**What happens:** the table omits these facts, which break at build or run:

| # | Fact | Site | Why it breaks |
|---|---|---|---|
| a | `Chart_group_declares_the_time_scale_dropdown` | [`GanttRibbonChartTests.cs:126-128`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:126) | pins the group's `dropDown` set as `[PlotTimeScale, SizeDropdown, Margin]`; after the change the only one left is `PlotTimeScale` |
| b | `The_size_dropdown_items_are_the_size_preset_catalogue_in_order` | [`GanttRibbonChartTests.cs:661-669`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:661) | reads `dropDown` id `ddnSize` and must become the four menu rows |
| c | `Ribbon_declares_getEnabled_on_each_control_exactly_once` | [`GanttRibbonXmlTests.Callbacks.cs:160-184`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.Callbacks.cs:160) | names `Margin`, `MarginCm`, `SizeDropdown`; a compile error once the constants go |
| d | `Chart_commands_are_disabled_when_another_sheet_is_active` | [`RibbonStateSnapshotTests.cs:390-392`](../tests/GanttCreator.AddIn.Tests/RibbonStateSnapshotTests.cs:390) | asserts `GetEnabled` for the two retired ids |
| e | `Margin_and_width_gates_are_disabled_when_the_active_sheet_is_not_the_gantt_sheet` | [`RibbonStateGateTests.cs:207-223`](../tests/GanttCreator.AddIn.Tests/RibbonStateGateTests.cs:207) | the 2026-12-02 live-defect guard for the margin/width gates; the plan says these getters retire but never says what proves the replacement keeps the same gate composition |

**Why it matters:** (a), (b) and (d) are red builds; (c) is a compile error; (e) is a guard for a defect the owner reported, dropped without being named — the opposite of AC7's "every deletion is named".
**Proof:** the citations above.
**Required correction:** add (a)–(e) to §10.2 and to steps 3/5, with the replacement assertion each one becomes.

### B9. The revert leaves the repository map describing controls it deletes (P0, false claim + repository rule)

**Where:** plan §4.3 closes with "Nothing else moves"; §16 excludes only `docs/STATUS.md`.
**What happens:** [`docs/REPO-MAP.md:371-376`](../docs/REPO-MAP.md:371) names the two date splits and all four constants as the current shipped surface.
**Why it matters:** `AGENTS.md` requires the map to be updated in the same change when a mapped entry point changes. After step 1 the map contradicts the XML and `RibbonControlIds` — the drift the map exists to prevent.
**Proof:** both citations.
**Required correction:** add the map update to step 1 and remove "Nothing else moves".

### B10. The ordered-pin row and the keytip row are set errors (P0 under the arithmetic rule)

**Where:** plan §10.1, rows "Ordered `getEnabled` pin" and "Keytips".
**What happens:**
- the pin query selects `button`, `toggleButton`, `dropDown`, `menu`, `editBox` only — **not** `splitButton` ([`GanttRibbonXmlTests.cs:420-429`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:420)). It therefore retires **four** entries, not "4 … + 2 containers". It also has **46** entries today, not 73 (I counted the pinned list at [`:432-541`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:432)); after the change it is **54**.
- the entries are grouped **by element type** (buttons, then toggleButtons, then dropDowns, then menus, then editBoxes), not "in document order" across types.
- the keytip pin asserts presence, uniqueness and length only; it has **no count** ([`GanttRibbonXmlTests.Callbacks.cs:352-385`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.Callbacks.cs:352)). "Exact count re-derived by the pin" is false. The `+8` arithmetic is right (12 new actionable controls − 4 released ids) because menus are excluded from that pin — but all 12 also need a screentip and a supertip, which the allocation table does not mention.
**Proof:** the citations above.
**Required correction:** restate both rows as above.

---

## 5. Non-blocking findings

### N1. The Chart group grows by two row heights, and the plan asks the wrong height question

Both rows that become splits are **normal-height** today ([`Ribbon.xml:248`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:248), [`:258`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:258)). A `large` split beside a caption makes its row large; the split pin forces `size="large"` ([`RibbonLayoutContractTests.cs:499`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:499)), so the rows cannot be shrunk. The Chart group therefore goes from two large rows to four, which is the "renders without extra height" property the increment-1 Office gate is still owed on. The plan's U4 asks about "a `dropDown` below a `large` split" — a shape the plan does not build — and R5 discusses width only. **Pay back:** state the two-row height growth in R5 and measure it at 1366/1920/2560 in the live gate.

### N2. Glyph count 34 is conditional

The catalogue is keyed by control id ([`RibbonGlyphCatalog.g.cs:114-131`](../src/GanttCreator.AddIn/RibbonGlyphCatalog.g.cs:114)) and every `getImage="GetGlyph"` control must appear. §10.1 counts two additions (`btnSizeSetup`, `btnMarginSetup`) → 34. If `btnCustomStylesEdit` follows the `mnuFix` Validate row and carries `getImage` ([`Ribbon.xml:330`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:330)), it is 35. State which, because the glyph gate fails on the difference.

### N3. The `RibbonGlyphAssetsTests` retarget is vacuous

`The_size_dropdown_carries_no_glyph` ([`RibbonGlyphAssetsTests.cs:186-203`](../tests/GanttCreator.AddIn.Tests/RibbonGlyphAssetsTests.cs:186)) pins the owner's ruling that Size shows no icon. Retargeting it to `mnuSize` asserts that a menu has no image — nobody sets one. The owner's new request gives the Size primary a glyph, so the old ruling is superseded. **Pay back:** delete the fact by name and replace it with "both primaries carry `GetGlyph`; every menu row carries no `image`/`imageMso`", which pins the new ruling instead of a tautology.

### N4. Form field set: honest, but say what is excluded once

Four fields is the right set for page geometry. `SizePreset` already encodes orientation ([`SizePreset.cs:41-46`](../src/GanttCreator.Core/SizePreset.cs:41)), so no orientation input is missing; the height is a measurement cache and correctly read-only. Keys that exist and are not page layout — `ExportIncludeDataPanel`, `ExportIncludeLegend`, `ShowTitle`, `LegendPosition`, `AlternateBanding` ([`GanttCatalogues.cs:370-375`](../src/GanttCreator.Core/GanttCatalogues.cs:370)) — should be named once in §7.1 so the exclusion reads as a decision. `ExportIncludeDataPanel` in particular changes the exported canvas width, so a reader will ask.

### N5. Step 1's split-count wording contradicts itself

§4.3 says "Split count 12 → 11 → 10"; §13 step 1 says "split pin 12 → 10". One revert removes both splits at once, so it is 12 → 10.

### N6. `Enum.GetNames<GanttPlotMargin>()` yields four names, not three

§11 says "The four size row ids and three margin row ids come from `SizePresets.All` and `Enum.GetNames<GanttPlotMargin>()`". The enum has four members including `Custom` ([`PlotMargins.cs:24-33`](../src/GanttCreator.Core/PlotMargins.cs:24)); the Custom row is separate in the plan. Harmless, but the sentence should say "the three preset names, with `Custom` excluded".

### N7. The `Custom` row and the primary are the same command

`SizeCustom` and `btnSizeSetup` both end at `OnPageSetupClick` on the same section (§7.3). The owner asked for Custom to open the form, so the row must stay; the duplication is therefore the primary's. The plan should say so rather than present "Custom size..." as a distinct destination. Consequence is small: a user sees two entries to one dialog. **Pay back:** one sentence in §6.2 and D3-5's option table.

---

## 6. Recomputed arithmetic

### 6.1 Today (verified)

| Baseline | Value | Evidence |
|---|---|---|
| Command ids | **73** | [`RibbonLayoutContractTests.cs:32-114`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:32), count at [`:317`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:317) |
| `onAction` names | **46** | [`:117-165`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:117) |
| `onChange` names | **4** | [`:173-179`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:173) |
| Gate map | **85** = 73 commands + 12 splits | [`:186-281`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:186); `GateMap` at [`:547-560`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:547) |
| Splits | **12** | [`:487`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:487) |
| Ordered `getEnabled` pin | **46 entries** | [`GanttRibbonXmlTests.cs:432-541`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:432) |

`CommandElements` is `button`, `toggleButton`, `dropDown`, `editBox`, `checkBox` ([`RibbonLayoutContractTests.cs:300-307`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:300)); split containers are counted only by the gate map. `gallery` is not in either set — a point that matters if B1 is adopted.

### 6.2 Final state

| Baseline | Today | Retired | Added | Final | Plan | Match |
|---|---|---|---|---|---|---|
| Command ids | 73 | 4 | 12 | **81** | 81 | ✅ |
| `onAction` names | 46 | 2 | 3 | **47** | 47 | ✅ |
| `onChange` names | 4 | 2 | 0 | **2** | 2 | ✅ |
| Gate map | 85 | 6 | 15 | **94** | 94 | ✅ |
| Splits | 12 | 2 | 3 | **13** | 13 | ✅ |
| Ordered `getEnabled` pin | 46 | 4 | 12 | **54** | "73-entry set", rewritten | ❌ set error (B10) |
| Keytip count | none pinned | 4 | 12 | **+8** | +8 | ✅, but no count exists (B10) |

### 6.3 Exact sets

**Retired command ids (4):** `ddnSize`, `ddnMargin`, `edtSizeWidthCm`, `edtMarginCm`.
**Added command ids (12):** `btnCustomStylesEdit`, `btnSizeSetup`, `btnMarginSetup`, `A4Portrait`, `A4Landscape`, `Presentation16x9`, `Presentation4x3`, `SizeCustom`, `Narrow`, `Normal`, `Wide`, `Custom`.
**Retired `onAction` (2):** `OnSizeChange`, `OnMarginChange`.
**Added `onAction` (3):** `OnSizeRowClick`, `OnMarginRowClick`, `OnPageSetupClick`. (`btnCustomStylesEdit` reuses `OnThemeSettingsClick`, already in the 46 — [`RibbonLayoutContractTests.cs:137`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:137).)
**Retired `onChange` (2):** `OnSizeWidthCmChange`, `OnMarginCmChange`.
**Splits removed (2):** `spbPlotStart`, `spbPlotFinish`.
**Splits added (3):** `spbThemeSettings`, `spbSize`, `spbMargin`.
**Retired gate entries (6):** the four commands above + the two splits.
**Added gate entries (15):** the 12 commands above + the three splits.

### 6.4 Step-by-step (what each commit's baselines must be)

| After step | Commands | `onAction` | `onChange` | Gate map | Splits | Ordered pin |
|---|---|---|---|---|---|---|
| 1. Revert | 73 | 46 | 4 | **83** | **10** | 46 |
| 2. Format | 74 | 46 | 4 | **85** | 11 | 47 |
| 3. Chart splits | **83** | **46** (or 47 if a third handler is named) | 4 | **96** | 13 | 56 |
| 4. Form | 83 | **47** | 4 | 96 | 13 | 56 |
| 5. Labels/retirements | **81** | 47 | **2** | **94** | 13 | **54** |

The plan's step 3 states 81 / 47 / 94 / 13; only the split count is right for that commit. The plan's step 5 states "71 ids"; that number belongs to the no-split variant, not to this one.

---

## 7. Recommended answers to the plan's decisions

| # | Plan's recommendation | Recommended answer | Because |
|---|---|---|---|
| **D3-1** | (a) now; (b) `dynamicMenu` behind a host spike | **(a) now, for a different reason — and add (d) "no theme split yet".** If the owner wants a real projection, the spike should test a **`gallery` in the menu** as well as `dynamicMenu`; the gallery is documented and reuses every callback, but it hides the assigned style while the menu is closed, which is the true argument for (a). | B1, B3 |
| **D3-2** | (a) two splits with `toggleButton` rows, 81 ids; (b) no splits, 71 ids | **New (c): two splits with `gallery` menus — 71 ids, existing callbacks, one unshipped control type.** Choose (a) only if the owner specifically wants row-shaped menus and accepts 81 ids and the `getPressed` requery unknown. (b) contradicts the brief. | B1, B2, §3.2 |
| **D3-3** | (a) four fields, height read-only | **(a)**, with the width clamp corrected to the measured workable minimum and `Custom` constructed, not looked up. | B4 |
| **D3-4** | (a) retire the two boxes | **(a).** No capability is lost; the margin value stays visible in the caption, and the width keeps a label. State that the margin's read-only visibility is now the caption, not a control. | V10 |
| **D3-5** | (a) two subject labels | **(a)**, and add one line: the Size primary and the `Custom` row open the same dialog, so the primary is the duplicate. | N7 |

**Missed decision — D3-6:** *"Are the preset rows `toggleButton`s or `button`s with a state image, and is the menu a row list or a `gallery`?"* This is the decision that sets the contract cost (81 vs 71) and the live risk (U2). It cannot be left to implementation.

**Missed decision — D3-7 (small):** *"Does the owner accept two Chart rows growing to large height?"* The split pin makes it unavoidable; the answer should be recorded before the live gate measures it.

---

## 8. Residual risk, and what only a live Excel host can prove

### What this review could not settle

| # | Unknown | What would settle it |
|---|---|---|
| R1 | Whether `gallery` may sit in a menu **and** render its selection in this tab's theme | The `MenuRegular` child list (the plan's own §3 C2) plus one disposable host spike; no automated gate can see it |
| R2 | Whether `getContent`'s returned markup is the same customUI dialect | A live-host spike recorded in `docs/STATUS.md`, as the plan says |
| R3 | Whether Excel re-queries `getPressed`/`getImage` when a menu opens | Live host; the repo mitigates with `InvalidateControl` on click (the duration path, [`GanttRibbonChartTests.cs:290-304`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:290)) |
| R4 | The Chart and Format group widths and heights at 1366/1920/2560 | Live host measurement, recorded not asserted |

### Only a live host can prove

- the tab loads with 13 splits, including two new large splits inside horizontal rows;
- both new menus open with the current item marked (ticked or pressed), and the mark follows a selection;
- the theme split's menu row opens the dialog, and `ddnCustomStyle` below it still assigns to the selected row;
- the form opens from all four entry points on the Ribbon `onAction` thread, and one OK is one writer call;
- a refused write reports **and** restores the ribbon to the stored values;
- the stacked readouts render without growing the group beyond the accepted height;
- the measured group widths and heights.

### Out of scope for this review

`docs/02-ARCHITECTURE.md`, ADR-0007, ADR-0050, ADR-0065, ADR-0078 and `docs/08-TEST-CHECKLIST.md` were not read. Their rules were taken from `AGENTS.md`, which is authoritative and was read. `GanttRibbonCommandTests`, `AddRowRibbonTests`, `ParentChildRibbonTests` and the raster/Office suites were not inspected; a test fact there that names a retired id would be found by the compiler or the first build.

---

NEXT: architect mode revises D3-1, D3-2, the form's apply contract, and step 3; then this mode re-reviews the changed sections. No product code, test or doc outside this review was modified.
