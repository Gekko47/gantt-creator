# Ribbon icon and Page setup form refinement plan — review

**VERDICT: Request changes.**

**SCOPE:** [`plans/RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md`](plans/RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md), all seven items and decisions D1–D8. Verified against the shipped ribbon, the contract tests, the glyph generator and gate, the Page setup form and its test seams, the Microsoft Learn pages the plan cites, and `git status`. Product code was read, not changed.

**COUNTS:** 6 blocking, 10 non-blocking.

**TOP RISK:** The two-tone glyph gate in A7 contradicts the plan's own icon audit. It would fail on the six single-colour column icons, or force a redesign of icons the owner did not complain about.

---

## Findings

| # | Severity | Where | Issue |
|---|---|---|---|
| B1 | Blocking | Plan lines 5–6; working tree | The plan builds on 44 staged, uncommitted paths but never requires committing them first. |
| B2 | Blocking | Plan A7.2 rows 50–55; A7.5 item 3 | "Both colours present, no third colour" contradicts the single-colour icons in the audit. |
| B3 | Blocking | Plan A4 lines 291–300 | The zero-style rule uses a count that includes the leading `None` row, so "all rows hidden" cannot hold. |
| B4 | Blocking | Plan U2 line 60; A4 lines 300–301 | No fallback if a menu containing only a titled separator does not open in Excel. |
| B5 | Blocking | Plan A1, A4, A5 acceptance tests | Three concrete test updates are missing: one margin gate assertion and two ordered gated pins. |
| B6 | Blocking | Plan A2 lines 186–193 | The new 32 px page/slide glyphs are not referenced by the glyph gate's hard-coded list, so A2 ships red. |
| N1 | Non-blocking | Plan A2 lines 181–214 | The private `SizeGlyphSlug` mapper has no test seam, so the stated slug assertion cannot be written like the existing `GetGlyph` test. |
| N2 | Non-blocking | Plan line 490; `PageSetupRequest.cs` | The plan says the warning text starts with `Error:`; it does not today. |
| N3 | Non-blocking | Plan A7.2 | The colour basis column does not cite sources, and the PowerPoint "brand red-orange" is not the assigned hex. |
| N4 | Non-blocking | Plan lines 634–636 | "Five rows marked exception" is four rows plus two lock states. |
| N5 | Non-blocking | Plan A7.2 row 43 | Warnings use blue although amber is an industry warning standard, contrary to the plan's own precedence. |
| N6 | Non-blocking | Plan A7.4 lines 684–686 | Determinism is asserted, not proven. A SHA-256 manifest does not prove a repeat render is byte-identical. |
| N7 | Non-blocking | Plan A7.4 lines 680–683 | The manifest location is undecided, and the manifest test is optional. |
| N8 | Non-blocking | Plan A1 lines 119–121 | The primary margin id stays in the state table after its XML gate changes; the justification is inaccurate. |
| N9 | Non-blocking | Plan A4 line 367 | `CustomStyleRibbonTests` is named by file, not by the four facts that change. |
| N10 | Non-blocking | Plan A6 acceptance tests | The form refactor does not name the command-level stubs that exercise the preserved seam. |

---

## Blocking findings

### B1. The R5.27 baseline is staged, not committed

**Where:** Plan lines 5–6; [`git status --short`](plans/RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:5).

**What happens:** The plan records that R5.27 is "staged but uncommitted across 44 paths" and treats it as done. It then starts a new increment order without a pre-flight commit.

**Why it matters:** `git status --short` shows 44 staged paths (`M` and `A`) plus the untracked plan. If the implementer commits the tree at the end of A3, the first R5.28 commit carries 44 unrelated R5.27 paths. That breaks the contract's one-concern-per-commit rule. It also makes the "green R5.27 baseline" impossible to review as its own change. `verify.ps1` requires a clean tree, so the baseline cannot be verified either.

**Proof:** `git status --short` output in this review shows 44 staged entries and one untracked plan. The plan's own line 5 states "staged but uncommitted".

**Correction required:** Add a pre-flight step at the start of §D. Commit R5.27 as its own coherent commit or commits. Run `pwsh -NoProfile -File scripts/verify.ps1` on the clean tree. Record the commit id in the plan and in `docs/STATUS.md`. Only then start commit 1 of R5.28.

### B2. The exact-two-colour gate contradicts the audit

**Where:** Plan A7.2 rows 50–55 ([`plans/RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:625`](plans/RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:625)); plan A7.5 item 3 ([`plans/RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:695`](plans/RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:695)); [`gen-ribbon-glyphs.ps1:495`](scripts/gen-ribbon-glyphs.ps1:495); [`check-ribbon-glyphs.ps1:109`](scripts/check-ribbon-glyphs.ps1:109).

**What happens:** A7.2 assigns `colType`, `colActivityID`, `colDescription`, `colStart`, `colFinish` and `colDuration` a **single** colour (`Green single` / `Dark Blue single`). A7.5 requires every PNG to contain **both** the declared primary and accent colour and **no third colour**.

**Why it matters:** The gate cannot pass its own audit. Either the six tick/dash assets must gain an invented accent, which changes icons nobody complained about, or the gate must special-case them. The plan does neither. A second problem sits beside it: [`gen-ribbon-glyphs.ps1:495`](scripts/gen-ribbon-glyphs.ps1:495) draws each geometry item in sequence with a pen. Where two strokes overlap, antialiasing blends primary and accent into a third colour. The current gate tolerates this because every glyph has one stroke ([`check-ribbon-glyphs.ps1:130`](scripts/check-ribbon-glyphs.ps1:130)).

**Proof:** Read the audit rows and the gate rule. The generator's draw loop is sequential. The current checker measures one alpha-weighted mean, not a two-colour classification.

**Correction required:** Define a `Single` or `TwoTone` field in the pair and manifest schema. A single-colour asset must contain one exact declared colour. A two-tone asset must contain both. Add a named subset of assets that must be two-tone, so the gate cannot force a redesign of the tick/dash rows. State the blend policy for overlapping strokes: either draw each colour on a separate layer, or allow a measured band of blended pixels and test it. Add gate self-tests for a good single-colour asset, a good two-tone asset, a missing accent, a third colour, and an overlap blend.

### B3. The zero-style theme menu cannot hide every row under the current count

**Where:** Plan A4 lines 291–300 ([`plans/RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:291`](plans/RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:291)); [`CustomStyleRibbonTests.cs:175`](tests/GanttCreator.AddIn.Tests/CustomStyleRibbonTests.cs:175); [`CustomStyleRibbonTests.cs:243`](tests/GanttCreator.AddIn.Tests/CustomStyleRibbonTests.cs:243); [`RibbonStateService.State.cs:1445`](src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1445).

**What happens:** D2 option (a) makes a row visible when its index is within the custom-style count. The existing count always includes the leading `None` clear item. With zero user styles the count is 1, so row 1 (`None`) is visible. The plan's zero-style target says "all rows hidden".

**Why it matters:** The owner's complaint is the zero-style state. Under the plan's rule that state still shows a row. The plan's new tests cover one style and no selection, but not zero styles.

**Proof:** `CustomStyleRibbonTests` asserts `GetCustomStyleCount() == 1` with no custom styles, and `None` is that row. The visibility predicate reads the count.

**Correction required:** Define the predicate against user-created styles, not the `None`-inclusive count. For example, `HasUserCustomStyles()` returns `GetCustomStyleCount() > 1` (or the registry count excluding the clear item). Use it for the header text and for row visibility. Add `Zero_user_styles_hides_every_style_row_and_shows_the_empty_header`. State whether the `None` row should remain visible at zero styles; if it should, change the target text and the test accordingly.

### B4. No fallback for a menu that contains only a titled separator

**Where:** Plan U2 (line 60); A4 lines 300–301 ([`plans/RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:300`](plans/RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:300)).

**What happens:** The plan moves `sepThemeStyles` to the first child, gives it `getTitle`, and removes `btnCustomStylesEdit`. With zero styles the menu's only child is a titled separator. The plan says the live gate must check it, but it supplies no fallback.

**Why it matters:** Microsoft documents `title` and `getTitle` on `menuSeparator`, and documents that `getTitle` shows text instead of a line. I verified both on the `MenuSeparator` class page and the 2007 Fluent Ribbon Part 3 page. Neither source proves that Excel opens a menu whose only child is a separator. If it does not, the owner's exact zero-style case is broken.

**Proof:** Microsoft Learn `MenuSeparator` page contains `title` and `getTitle`. The Part 3 page contains `getTitle` and the "instead of" wording. The separator-only menu is not documented. U2 remains unknown.

**Correction required:** Add an explicit fallback. If the live check fails, keep one visible row in the zero-style state. The smallest fallback is to retain `btnCustomStylesEdit` as a disabled row with the text `No custom styles yet`, or to keep D2 option (c). Record the observed live result in the work item. Add the fallback to D2 as a conditional branch.

### B5. Three test updates are missing, so the affected commits ship red

**Where and what:**

1. **A1.** [`GanttRibbonChartTests.cs:228`](tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:228) asserts `spbMargin` carries `getEnabled="GetEnabled"`. A1 changes it to `GetMarginEnabled`. The plan's A1 acceptance tests name `RibbonLayoutContractTests.ExpectedGateMap`, the custom-mode test and `RibbonStateGateTests`, but not this assertion.
2. **A5.** [`GanttRibbonXmlTests.cs:518`](tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:518) is the ordered gated-control pin. It lists `DuplicateChart` before `RepairConfig` and `ValidateSheet`. Moving `btnDuplicateChart` after `spbFix` changes document order, so the pin must move. The plan does not name it.
3. **A4, D2 option (a).** The same ordered pin at [`GanttRibbonXmlTests.cs:460`](tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:460) gains 20 `styN` ids when the rows receive `getEnabled`. The plan names the gate map and the two "no getEnabled" assertions, but not this pin.

**Why it matters:** Each increment is meant to be independently green. These tests fail on the commit as planned. The plan's own §D requires targeted tests and `verify-quick` per commit.

**Proof:** Read the three assertions. The A1 attribute is `GetEnabled` today. The A5 pin order is `Warnings`, `DuplicateChart`, `RepairConfig`, `ValidateSheet`. The A4 pin is the complete ordered gated set.

**Correction required:** Add the exact edits to the acceptance tests for A1, A5 and A4. For A1, change line 228 to `GetMarginEnabled`. For A5, move `DuplicateChart` after `ValidateSheet`. For A4, insert the 20 `styN` ids after `ThemeSettings` in the ordered list, and note that the list is pinned in document order per element type.

### B6. The new 32 px page glyphs would be orphans in the glyph gate

**Where:** Plan A2 lines 186–193 ([`plans/RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:186`](plans/RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:186)); [`gen-ribbon-glyphs.ps1:399`](scripts/gen-ribbon-glyphs.ps1:399); [`check-ribbon-glyphs.ps1:334`](scripts/check-ribbon-glyphs.ps1:334); [`check-ribbon-glyphs.ps1:361`](scripts/check-ribbon-glyphs.ps1:361).

**What happens:** A2 removes `btnSizeSetup` from `$controlGlyphs`, adds `page-portrait`, `page-landscape`, `slide-16x9` and `slide-4x3` geometry, and adds `page-portrait|32`, `page-landscape|32`, `slide-16x9|32`, `slide-4x3|32` and `scaling|32` to `$stateGlyphs`. It then says the checker's "state-glyph list" verifies them.

**Why it matters:** `check-ribbon-glyphs.ps1` has no state list fed by the generator's `$stateGlyphs`. Its referenced set is built from three sources: controls that declare `getImage="GetGlyph"` and appear in the catalogue, catalogue constants at 16 px, and the hard-coded `$primaryGlyphs` list at 32 px. The four new slugs are none of these. Their PNGs would be reported as orphans, and A2's own "no orphan" acceptance test would fail.

**Proof:** The checker's `$referenced` set is built at lines 292–358. The orphan check at lines 361–368 fails on every themed PNG not in that set.

**Correction required:** Name the exact checker edit. Add the four new slugs and `scaling` to `$primaryGlyphs`, or introduce a shared `$stateGlyphPairs` list that the generator and checker both read. Add a self-test that a new 32 px asset absent from the list is reported as an orphan.

---

## Non-blocking findings

### N1. The size-glyph callback has no test seam

**Where:** Plan A2 lines 181–214; [`GanttRibbon.Callbacks.cs:154`](src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:154).

**What happens:** The plan says the mapping lives in a **private static** `SizeGlyphSlug`, while the acceptance test "asserts the slug for all four presets". `GetGlyph` is testable because it has an internal two-argument overload that takes an injected resolver. A private mapper has no such seam.

**Correction:** Mirror the `GetGlyph` pattern. Add an internal `GetSizeImage(IRibbonControl?, RibbonStateService)` or an internal resolver overload so the test can observe the slug without decoding a picture.

### N2. The `Error:` prefix does not exist today

**Where:** Plan line 490; [`PageSetupRequest.cs:67`](src/GanttCreator.AddIn/PageSetupRequest.cs:67), [`PageSetupRequest.cs:84`](src/GanttCreator.AddIn/PageSetupRequest.cs:84), [`PageSetupRequest.cs:96`](src/GanttCreator.AddIn/PageSetupRequest.cs:96), [`PageSetupRequest.cs:107`](src/GanttCreator.AddIn/PageSetupRequest.cs:107), [`PageSetupRequest.cs:113`](src/GanttCreator.AddIn/PageSetupRequest.cs:113).

**What happens:** The plan says the warning text starts with `Error:` so colour is not the only signal. The current messages are "No page setup values were supplied.", "Unknown page size '...'." and similar. None starts with `Error:`.

**Correction:** Either add the prefix in `PageSetupForm.OkButton_Click` when setting the label text, or drop the claim. Add a test that asserts the visible message carries the prefix.

### N3. The colour basis is not sourced or auditable

**Where:** Plan A7.2, all rows ([`plans/RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:574`](plans/RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:574)).

**What happens:** The Basis column says "industry: destructive = red", "industry: critical = red" and "industry: PowerPoint brand red-orange" without a source. The PowerPoint row assigns Kroll Punch `#E2665C`, which is not the Microsoft PowerPoint brand colour and is a Kroll secondary. The brand document that supplies the approved pairs is not in the repository.

**Correction:** Add a Source column with a URL for each industry claim, or mark each as "convention, no primary source". For PowerPoint, use the Microsoft brand hex with a source, or state that Punch is a Kroll approximation and include it in D5. Record the exact approved-pair list in the plan or a committed note.

### N4. The red-exception count is wrong

**Where:** Plan lines 634–636 ([`plans/RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:634`](plans/RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:634)).

**What happens:** The text says "the five rows marked 'exception' plus the two closed-lock states". The table marks four rows: `entCriticalInterval`, `entCriticalMilestone`, `btnRemove` and `btnSendToPowerPoint`. The lock rows are separate.

**Correction:** Correct the count to four plus the two locked states, or add the fifth row if one was intended. Make the exception list machine-readable in the manifest so the count cannot drift.

### N5. Warnings use blue although amber is an industry standard

**Where:** Plan A7.2 row 43 ([`plans/RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:618`](plans/RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:618)); plan A7.1 rule 1 ([`plans/RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:537`](plans/RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:537)).

**What happens:** The plan's first colour rule says the industry standard wins. The warnings row says "no brand amber; shape carries meaning" and assigns Blue + Sky Blue. Amber is the common warning standard.

**Correction:** Either use a standard warning amber with a source, or state that the brand rule overrides the industry rule for this row and make it part of D5. Do not leave the contradiction implicit.

### N6. Determinism is asserted, not proven

**Where:** Plan A7.4 lines 684–686 ([`plans/RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:684`](plans/RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:684)); [`gen-ribbon-glyphs.ps1:38`](scripts/gen-ribbon-glyphs.ps1:38).

**What happens:** The plan says the generator is deterministic and the manifest carries SHA-256. The gate recomputes the hash of the committed asset and compares it with the committed manifest. If both were regenerated together, a non-deterministic render still passes.

**Correction:** Add a proof step. Render the whole set twice to a temporary folder and compare hashes, or add a `-Verify` mode that renders to a temp folder and compares with the committed assets. Run it in the gate. Record the result.

### N7. The manifest location is undecided

**Where:** Plan A7.4 lines 680–683; plan A7.5 acceptance test lines 714–716.

**What happens:** The plan offers `scripts/ribbon-glyph-manifest.json` or `src/GanttCreator.AddIn/Resources/ribbon-glyph-manifest.json`. The in-process test is optional "if the manifest is embedded or accessible". A plan should decide.

**Correction:** Choose one path. Recommended: `scripts/ribbon-glyph-manifest.json`, outside the embedded Resources folder, so the add-in payload does not grow. State that the manifest test is PowerShell-only, or add it to `RibbonGlyphAssetsTests` by reading the file.

### N8. The margin primary becomes a dead state-table arm

**Where:** Plan A1 lines 119–121 ([`plans/RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:119`](plans/RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:119)); [`RibbonState.cs:409`](src/GanttCreator.AddIn/RibbonState.cs:409).

**What happens:** A1 binds both `spbMargin` and `btnMarginSetup` to `GetMarginEnabled`. `GetMarginEnabled` reads `GetEnabled(MarginSplit)` and `IsCustomSize`. After the change no XML control binds `GetEnabled` for `btnMarginSetup`, so the `MarginSetup` arm in `RibbonState.IsEnabled` is no longer consulted. The plan says the container and primary ids "stay in the truth table for the non-custom and non-Gantt-sheet cases". That is true for the container, not for the primary.

**Correction:** Either remove the `MarginSetup` arm and its state assertions, or state that it is retained as a tested predicate with no XML binding. Do not claim it is still consulted.

### N9. The custom-style test changes are named by file, not by fact

**Where:** Plan A4 line 367; [`CustomStyleRibbonTests.cs:120`](tests/GanttCreator.AddIn.Tests/CustomStyleRibbonTests.cs:120) through [`CustomStyleRibbonTests.cs:196`](tests/GanttCreator.AddIn.Tests/CustomStyleRibbonTests.cs:196).

**What happens:** The plan says "replace the selection-bound visibility facts with the new list/availability split". Four facts assert the old rule: `The_style_menu_is_unavailable_when_the_selection_is_not_one_body_row`, `The_style_menu_is_unavailable_for_a_non_style_type_even_with_custom_styles`, `The_style_menu_is_unavailable_when_no_custom_style_exists`, and the positive availability pair. The plan does not name them or their new expected values.

**Correction:** Name the four facts and state the new assertion for each. Keep the `IsCustomStyleMenuAvailable` facts for enablement; move the visibility facts to the new count rule.

### N10. The form refactor does not name its command-level regression gates

**Where:** Plan A6 acceptance tests ([`plans/RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:514`](plans/RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:514)); [`PageSetupCommandTests.cs:309`](tests/GanttCreator.AddIn.Tests/PageSetupCommandTests.cs:309); [`PageSetupCommandTests.cs:392`](tests/GanttCreator.AddIn.Tests/PageSetupCommandTests.cs:392); [`RibbonDropdownContractTests.cs:94`](tests/GanttCreator.AddIn.Tests/RibbonDropdownContractTests.cs:94); [`GanttRibbonChartTests.cs:658`](tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:658).

**What happens:** The plan says the nine `PageSetupFormTests` facts pass unchanged, which is true because they search the whole control tree. It does not name the command-level tests whose stubs override `ShowPageSetupDialog(PageSetupForm)` and read `dialog.Section` and `dialog.InitialRequest`. Those stubs are the seam the plan preserves.

**Correction:** List `PageSetupCommandTests`, `RibbonDropdownContractTests` and the `StubPageSetupDialogService` in `GanttRibbonChartTests` as must-pass regression gates for A6. No edit is expected, but the gate must be named so a red run is not mistaken for an expected change.

---

## Decisions the owner must make

| # | Decision | Recommendation | Note |
|---|---|---|---|
| D1 | Margin split disable scope | **(a) disable the whole split** | It matches the owner's words and [`docs/02-ARCHITECTURE.md:317`](docs/02-ARCHITECTURE.md:317). The Size split remains the escape path. The margin primary no longer leaves custom size. |
| D2 | Theme menu zero-style shape | **(a), after B3 and B4 are fixed** | Option (a) is the only shape that shows a list at all times. The zero-style predicate and the separator-only fallback must be defined first. If the owner refuses the prior "hidden, never greyed" reversal, choose (c), but it does not fix the request. |
| D3 | Remove `btnCustomStylesEdit` | **(a) remove it** | The row repeats the primary's `OnThemeSettingsClick`. The written reason is sound: duplicate action, not a capability. The owner must rule because the retention contract forbids removal otherwise. |
| D4 | Page setup form shape | **(c) tabs without preview first** | The owner asked for alignment with Microsoft's dialog, not a preview. The preview adds a new control and DPI/high-contrast risk. Ship tabs first; add the preview as a later increment if the owner wants it. |
| D5 | Icon colour authority | **(a) with the brand source recorded** | The brand rules conflict: approved pairs include tertiary colours, but the tertiary rule restricts them to charts. Punch is a secondary colour used for actionable icons. The owner must approve that exception in writing. N3 and N5 must be resolved first. |
| D6 | Add Letter, Legal, A3, A5 | **(a) no new presets** | The four existing presets and `Custom` are the whole catalogue. Adding presets is a product and schema change, not a refinement. |
| D7 | Theme icon geometry if 32 px is poor | **(a) keep Lucide first** | The size defect is proven. A geometry change changes the icon's meaning; use it only after the live 32 px review. |
| D8 | Date-split ruling | **(b) codify the rule** | The rule already exists at [`docs/02-ARCHITECTURE.md:317`](docs/02-ARCHITECTURE.md:317). This is a confirmation, not a new decision. The plan may apply it without a ruling. |

D3 is the only decision that blocks a commit. A4 cannot ship without it. D1, D2, D4 and D5 block their own commits but not the decision-free first release of A3, A5 and A2.

---

## Claims verified true

- **F1, contract counts.** 100 command ids, 46 distinct `onAction`, 2 `onChange`, 113 gate-map entries, 13 splits, 8 groups and 20 style rows are pinned in [`RibbonLayoutContractTests.cs:32`](tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:32), [`RibbonLayoutContractTests.cs:120`](tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:120), [`RibbonLayoutContractTests.cs:182`](tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:182), [`RibbonLayoutContractTests.cs:193`](tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:193), [`RibbonLayoutContractTests.cs:297`](tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:297), [`RibbonLayoutContractTests.cs:535`](tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:535) and [`RibbonLayoutContractTests.cs:570`](tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:570).
- **F2, presets.** Only `A4Portrait`, `A4Landscape`, `Presentation16x9`, `Presentation4x3` and the runtime `Custom` key exist. See [`SizePreset.cs:65`](src/GanttCreator.Core/SizePreset.cs:65) through [`SizePreset.cs:101`](src/GanttCreator.Core/SizePreset.cs:101), [`Ribbon.xml:278`](src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:278) and [`RibbonControlIds.cs:417`](src/GanttCreator.AddIn/RibbonControlIds.cs:417). The plan is right to reject Letter, Legal, A3 and A5.
- **F3 and RibbonX legality.** `btnSizeSetup` carries `getImage="GetGlyph"` and `spbSize` carries no image attribute ([`Ribbon.xml:275`](src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:275)). The Microsoft Learn `SplitButton` class page for Office 2010 `customUI` contains `CT_SplitButton` and has no `getImage` token. `getImage` on the split container is not legal. The plan's placement on the primary is correct, not needlessly convoluted.
- **F4, theme menu shape.** `btnCustomStylesEdit` is a menu child after `sepThemeStyles`, inside `mnuThemeSettings` ([`Ribbon.xml:179`](src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:179), [`Ribbon.xml:200`](src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:200), [`Ribbon.xml:201`](src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:201)).
- **F5, theme glyph size.** The catalogue entry is 16 px ([`RibbonGlyphCatalog.g.cs:99`](src/GanttCreator.AddIn/RibbonGlyphCatalog.g.cs:99)) and the generator table agrees ([`gen-ribbon-glyphs.ps1:372`](scripts/gen-ribbon-glyphs.ps1:372)).
- **F6, style-row visibility.** The predicate requires an active chart, an initialised sheet, a style-key selection and at least one custom style ([`RibbonState.cs:438`](src/GanttCreator.AddIn/RibbonState.cs:438), [`GanttRibbon.Callbacks.cs:1456`](src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1456), [`GanttRibbon.Callbacks.cs:1466`](src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1466)).
- **F7, margin gates.** `spbMargin` and `btnMarginSetup` use `GetEnabled`; the four rows use `GetMarginEnabled` ([`Ribbon.xml:293`](src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:293), [`Ribbon.xml:296`](src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:296)). `GetMarginEnabled` composes the shared gate with `!IsCustomSize` ([`GanttRibbon.Callbacks.cs:1593`](src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1593)).
- **F8, architecture rule.** "Every split container carries the same gate as its primary" is stated at [`docs/02-ARCHITECTURE.md:317`](docs/02-ARCHITECTURE.md:317).
- **F9, Duplicate position.** `btnDuplicateChart` has no `size` and is the fourth child of `boxSheetStack` ([`Ribbon.xml:342`](src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:342), [`Ribbon.xml:353`](src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:353)). The Sheet group has three children: `spbRefresh`, `boxSheetStack`, `spbFix` ([`GanttRibbonXmlTests.cs:214`](tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:214)).
- **F10 and F11, form shape and tests.** The dialog is 392×280, uses `AutoScaleMode.Dpi`, absolute positions and a bottom panel ([`PageSetupForm.cs:230`](src/GanttCreator.AddIn/PageSetupForm.cs:230)). The nine facts find controls by `Name` through a recursive search and invoke `OkButton_Click` by reflection ([`PageSetupFormTests.cs:250`](tests/GanttCreator.AddIn.Tests/PageSetupFormTests.cs:250), [`PageSetupFormTests.cs:241`](tests/GanttCreator.AddIn.Tests/PageSetupFormTests.cs:241)). A tabbed form preserves those facts because the search is recursive.
- **F12, one stroke per palette.** The generator has one light and one dark stroke ([`gen-ribbon-glyphs.ps1:63`](scripts/gen-ribbon-glyphs.ps1:63)) and the checker compares one alpha-weighted mean ([`check-ribbon-glyphs.ps1:109`](scripts/check-ribbon-glyphs.ps1:109)).
- **F14, no date splits.** `boxChartDates` holds sibling controls only, and the test pins the absence of any split ([`Ribbon.xml:222`](src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:222), [`GanttRibbonXmlTests.cs:477`](tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:477)).
- **F15, invalidation.** `SetPreset`, `SetCustomSizeMode` and `ApplyPageSetup` all call `Invalidate()` ([`RibbonStateService.cs:1442`](src/GanttCreator.AddIn/RibbonStateService.cs:1442), [`RibbonStateService.cs:1470`](src/GanttCreator.AddIn/RibbonStateService.cs:1470), [`RibbonStateService.State.cs:702`](src/GanttCreator.AddIn/RibbonStateService.State.cs:702)).
- **`menuSeparator` with a title.** Microsoft Learn's `MenuSeparator` class page lists `title` and `getTitle`. The 2007 Fluent Ribbon Part 3 page documents `getTitle` as text instead of a line. The attribute is legal and documented to render text. The separator-only menu remains U2.
- **The icon audit is complete.** A7.2 covers 57 picture-bearing command ids. A7.3 lists 43 picture-free ids. Together they equal the 100 command ids in `ExpectedCommandIds`. No id is missing and none appears in both lists.
- **The form seams survive.** `SetValidatedRequestForTesting` ([`PageSetupForm.cs:198`](src/GanttCreator.AddIn/PageSetupForm.cs:198)), the virtual `ShowPageSetupDialog(PageSetupForm)` ([`RibbonStateService.State.cs:601`](src/GanttCreator.AddIn/RibbonStateService.State.cs:601)) and `StubPageSetupDialogService` ([`GanttRibbonChartTests.cs:658`](tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:658)) are all preserved by the plan's "Preserved contract" list.
- **The chart and icon colours are different values.** The activity tokens are `#00B0F0`, `#92D050`, `#00B050` and `#FF0000` ([`GanttCatalogues.cs:309`](src/GanttCreator.Core/GanttCatalogues.cs:309)). The proposed icon roles are `#14487F`, `#4C9FC8`, `#43B049`, `#C4D600`, `#E2665C` and `#003057`. The plan does not reuse the chart hexes.
- **The baseline is 44 staged paths.** `git status --short` shows 44 staged `M`/`A` entries plus the untracked plan.

## Claims verified false

- **"The message text starts with `Error:`."** False. See N2 and [`PageSetupRequest.cs:67`](src/GanttCreator.AddIn/PageSetupRequest.cs:67).
- **"The five rows marked 'exception' plus the two closed-lock states."** False. The table marks four rows, not five. See N4.
- **"PowerPoint brand red-orange."** Not established. The assigned `#E2665C` is Kroll Punch. No Microsoft PowerPoint brand source is cited. See N3.
- **"The new 32 px slugs are then verified through the state-glyph list."** False as written. The checker has no state list fed by the generator. See B6.
- **"The container and primary ids stay in the truth table for the non-custom and non-Gantt-sheet cases."** Half true. The container id is still consulted through `GetMarginEnabled`. The primary id is not consulted by any XML gate after A1. See N8.
- **"Zero styles: header says `No custom styles yet`, all rows hidden."** False under the current `GetCustomStyleCount()` semantics, which include the `None` row. See B3.

---

## Next

The architect revises B1–B6 and N1–N10. The owner rules D1–D8; D3 is required before A4. Code mode starts only after the revised plan and the R5.27 baseline commit.
