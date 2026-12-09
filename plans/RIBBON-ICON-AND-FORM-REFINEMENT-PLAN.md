# Ribbon icon and Page setup form refinement plan

**Status:** plan only, revision 2 plus the owner rulings of 2026-12-08. Nothing in `src/`, `tests/`, `scripts/` or `docs/` is changed by this document.
**Date:** 2026-12-08 (revision 2).
**Baseline:** R5.27 is **committed** as `218dfde1` before increment 1 and `verify.ps1` passes on a clean tree (step 0, §D.0). Revision 1 wrongly treated 44 staged paths as a usable baseline; the review's B1 is accepted.
**Method:** every claim about current code below was read from the listed files. Where this brief and the files disagree, the files win; the corrections are in §0.6. Microsoft primary documentation is cited in §0.5 and inline. No RibbonX attribute, callback or element is invented.

---

## Revision 2 — response to review

Source: [`plans/RIBBON-ICON-AND-FORM-REFINEMENT-PLAN-REVIEW.md`](RIBBON-ICON-AND-FORM-REFINEMENT-PLAN-REVIEW.md), verdict **Request changes**, 6 blocking and 10 non-blocking findings. All 16 are **accepted**. None is disputed: every finding was re-checked against the cited file and line, and each one holds. No finding is dropped.

The three structural changes a reader should notice first:

1. **The recolour is scoped to the 32 px assets only** (28 slug/size pairs). Every 16 px asset - including the six column tick/dash rows, both padlock pairs, Validate and Warnings - stays single-colour and byte-identical. This removes the gate-versus-audit contradiction (B2), the red-exception miscount (N4) and the amber contradiction (N5) at once, instead of special-casing each.
2. **The theme menu's empty state is carried by row 1, not by a titled separator.** No state exists in which a menu's only child is a `menuSeparator`, so B4 is closed by construction rather than by a fallback.
3. **The glyph gate's referenced set comes from a generator-emitted manifest**, replacing the checker's hard-coded 32 px list. B6 becomes structurally impossible rather than patched.

### R2.1 Disposition of every finding

| # | Finding | Verdict | What changed | Where |
|---|---|---|---|---|
| B1 | Plan builds on 44 staged R5.27 paths and never commits them | Accepted | Step 0: commit R5.27 as its own commit, run `verify.ps1` on a clean tree, record the commit id in `docs/STATUS.md`; no increment starts otherwise | §D.0, header |
| B2 | The exact-two-colour gate contradicts the audit and ignores stroke blending | Accepted, both limbs | (a) Recolour scoped to the 28 `slug|32` pairs, all 16 px assets byte-identical; (b) gate asserts each pixel lies on the primary-to-accent RGB segment within tolerance, so declared colours are the only sources and blends are permitted; `Ink` is a manifest field; named single-only set | §A7.1, §A7.2, §A7.5 |
| B3 | The zero-style rule keys off a count that includes the leading `None` row | Accepted | The emptiness rule reads `CustomStyleOptions` (user-created styles), never `GetCustomStyleCount()`; row 1 is always visible and always reads `None`, so emptiness is carried by enablement and rows 2-20, never by wording (D2) | §A4, §0.1 F16 |
| B4 | No fallback if a separator-only menu does not open | Accepted, resolved by design | The design no longer produces a separator-only menu: row 1 is always visible on the chart arm. The titled separator is dropped; U1/U2/U9 close. D2 rules row 1's label and D3 removes the duplicate `Custom styles...` row, so it is not a fallback | §A4, §0.4 |
| B5 | Three test pins break and are not named | Accepted | Exact edits named for `GanttRibbonChartTests.cs:228`, the ordered gated pin (`GanttRibbonXmlTests.cs:525`) and the same pin for the 20 `styN` rows (`:460`), plus every other site the same changes break (15 rows in R2.2) | §A1, §A4, §A5, §C |
| B6 | New 32 px page/slide glyphs would be orphans | Accepted | A2 adds the four slugs plus `scaling` to `$primaryGlyphs` and an orphan self-test; A7 replaces the list with the manifest asset set and proves set equality once | §A2, §A7.5 |
| N1 | `SizeGlyphSlug` has no test seam | Accepted | Internal resolver overload mirroring `GetGlyph(IRibbonControl?, Func<string?, object?>)`; slug assertions run off it | §A2 |
| N2 | The `Error:` prefix does not exist today | Accepted | Prefix added in `PageSetupForm.OkButton_Click` only; `PageSetupRequest` sentences untouched; new test asserts the visible prefix | §A6 |
| N3 | Colour basis is unsourced; PowerPoint is not Microsoft brand | Accepted | A source-status table: each "industry" claim marked convention with no primary source, or owner ruling; Punch stated as a Kroll approximation in D5 | §A7.1 |
| N4 | "Five exception rows" is four rows plus two lock states | Accepted | Now exactly four exception pairs, all at 32 px; the lock states are single-colour and outside the scope; the manifest carries `exception` per asset | §A7.2, §A7.4 |
| N5 | Warnings use blue although amber is the convention | Accepted | `btnWarnings` is a 16 px control and is outside the recolour scope; no amber claim is made and no contradiction remains | §A7.2 |
| N6 | Determinism is asserted, not proven | Accepted | `gen-ribbon-glyphs.ps1 -Verify` renders all 114 pairs to a temp folder and compares SHA-256 with the committed files; run from `verify.ps1`; the observed count is recorded | §A7.4 |
| N7 | Manifest location undecided, test optional | Accepted | Fixed at `scripts/ribbon-glyph-manifest.json`, outside the embedded Resources payload; the manifest contract is PowerShell-only and is stated as such | §A7.4 |
| N8 | The margin primary becomes a dead state-table arm | Accepted | The `MarginSetup` arm is deleted with its three state assertions; the justification is corrected | §A1 |
| N9 | Custom-style test changes named by file, not by fact | Accepted | The five facts are named with their new expected values | §A4 |
| N10 | Form refactor does not name its command-level gates | Accepted | `PageSetupCommandTests`, `RibbonDropdownContractTests` and `StubPageSetupDialogService` are named must-pass gates | §A6 |

### R2.2 Blocking findings in detail

#### B1 - the baseline must be committed first

Revision 1 opened with "staged but uncommitted across 44 paths" and then started an increment order. A first R5.28 commit would have carried 44 unrelated R5.27 paths, and `verify.ps1` (which requires a clean tree) could not have run at all.

Step 0 is now a hard precondition in §D.0: commit the 44 paths as R5.27's own commit or commits, run `pwsh -NoProfile -File scripts/verify.ps1`, record the commit id in `docs/STATUS.md` and in §D.0, and start increment 1 only from an empty `git status --short`. The implementation mode refuses to proceed otherwise; this is a stop condition, not a judgement call.

#### B2 - the ink gate: what it asserts and what it does not touch

Revision 1 failed twice here. First, A7.2 assigned the six tick/dash rows a single colour while A7.5 demanded both declared colours in every PNG. Second, the generator draws geometry item by item through one pen ([`gen-ribbon-glyphs.ps1:495`](../scripts/gen-ribbon-glyphs.ps1:495)); two pens would blend where strokes overlap, and the current checker only survives because every glyph has exactly one stroke ([`check-ribbon-glyphs.ps1:130`](../scripts/check-ribbon-glyphs.ps1:130)).

Resolution, option (c) of the review's list - a named subset **and** a redefined gate:

- **Scope.** Two-tone applies to exactly the 28 `slug|32` pairs (§A7.2 table A). Every `slug|16` pair stays single-stroke, single-colour, and **byte-identical** - 29 pairs, 58 files. The review's worse case (redesigning icons nobody complained about) cannot occur: none of the 16 px assets is touched by the A7 commit, and the A7 commit must show zero `-16.png` paths in `git diff --stat`.
- **Gate.** Per asset, with `P` = declared primary RGB, `A` = declared accent RGB (`A = P` for single):
  1. size is exact (unchanged);
  2. at least one pixel has `A > 0`;
  3. for **every** pixel with `A > 0`: `t = clamp(dot(p - P, A - P) / |A - P|^2, 0, 1)` (skip when `A = P`), `e = P + t(A - P)`, and `max(|p.r - e.r|, |p.g - e.g|, |p.b - e.b|) <= 12`. This permits a blend at any ratio along the segment and forbids any colour off it;
  4. `Ink = Single` asserts nothing further; `Ink = TwoTone` additionally asserts at least one pixel within 12 of `P` and one within 12 of `A`;
  5. the declared set is enforced: every `slug|32` asset must be `TwoTone`, every `slug|16` asset must be `Single`, and the six tick/dash plus four padlock slugs must appear only at 16 px as `Single`;
  6. manifest SHA-256 matches the file, and the pair is in the approved set or carries `exception: true` with a non-empty reason.
- **Blend proof.** A self-test synthesises a two-tone image whose overlapping stroke produces an exact 50 % pixel and asserts it passes; a third-colour image is rejected; a two-tone image missing its accent is rejected.

So "declared palette is the only source colour, blending permitted" is the rule, and the six tick/dash icons are not merely tolerated - they are outside the recolour.

#### B3 - the zero-style rule, stated against the real data

The collection is **not** the count. `GetCustomStyleCount()` always includes the leading `None` clear item: zero styles returns 1 ([`CustomStyleRibbonTests.cs:175`](../tests/GanttCreator.AddIn.Tests/CustomStyleRibbonTests.cs:175), `:243`), and the projection's item 0 is `None` (`:244`). Revision 1 used that count, so row 1 would have stayed visible with zero styles.

Revision 2 keys the rule on `CustomStyleOptions`, the user-created registry list that the shipped predicate already reads ([`RibbonState.cs:441`](../src/GanttCreator.AddIn/RibbonState.cs:441)). The off-by-one is not adjusted, it is removed: the `None` row is never counted.

- `HasUserCustomStyles()` = `CustomStyleOptions is { Count: > 0 }` (same expression the shipped `IsCustomStyleMenuAvailable` uses).
- Row 1 (index 0) is visible whenever the chart arm is live. Its label is `None` in both states (D2 - the existing projection, not a new phrase); it is enabled only when `IsCustomStyleMenuAvailable()`.
- Rows 2..20 (index 1..19) are visible only when `HasUserCustomStyles()` and `index < CustomStyleOptions.Count`.

The target text changes accordingly: the zero-style state is **one visible, disabled row reading `None`**, not "all rows hidden". Row 1 keeps the existing `RibbonDropdownProjection.GetCustomStyleItemLabel` result, so `The_leading_item_is_the_none_clear_item_and_count_includes_it` keeps asserting `None` unchanged and `GetCustomStyleRowLabel` gains no index-0 branch.

#### B4 - no separator-only menu exists to fall back from

Revision 1 moved `sepThemeStyles` to the first child, gave it `getTitle`, and removed the dialog row - leaving a menu whose only child was a titled separator, a shape Microsoft documents the attributes for but not the behaviour of. Revision 2 removes the titled separator from the design, so there is nothing to fall back from:

- `sepThemeStyles` is deleted with `btnCustomStylesEdit` (D3); it existed only to separate the dialog row.
- No `getTitle` callback is added anywhere, so `RibbonCallbackSignatureTests` gains no `menuSeparator|getTitle` rule and U1/U2/U9 close.
- Row 1 is always visible on the chart arm, so `mnuThemeSettings` always has at least one visible child - proven by `getVisible` on a `button`, the most heavily used projection on this ribbon, not by an unproven separator.

D2 ruled the wording to `None`, so no empty-state sentence exists, and D3 closes the dialog-row alternative.

#### B5 - the named test pins and their exact corrections

Revision 1 said "tests will be updated". These are the edits:

| Item | File and line | Today | Exact correction |
|---|---|---|---|
| A1 | [`GanttRibbonChartTests.cs:228`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:228) | `Assert.Equal("GetEnabled", marginSplit.Attribute("getEnabled")?.Value)` | `"GetMarginEnabled"` |
| A1 | [`GanttRibbonChartTests.cs:570`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:570) | `Custom_mode_disables_the_margin_presets_and_keeps_the_primary_live` | Replaced by `Custom_mode_disables_the_whole_margin_split_and_keeps_the_size_split_live` (§A1) |
| A1 | [`RibbonStateGateTests.cs:236`](../tests/GanttCreator.AddIn.Tests/RibbonStateGateTests.cs:236) | asserts `MarginSetup` false off the Gantt sheet | Delete the line; the arm is deleted (§A1, N8) |
| A1 | [`RibbonStateSnapshotTests.cs:399`](../tests/GanttCreator.AddIn.Tests/RibbonStateSnapshotTests.cs:399) | asserts `MarginSetup` false in FirstRun | Delete the line |
| A4 | [`GanttRibbonXmlTests.cs:460`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:460) | ordered gated pin, buttons between `ThemeSettings` (`:495`) and `CustomStylesEdit` (`:499`) | Insert the 20 ids `sty1..sty20` in document order after `ThemeSettings`; `CustomStylesEdit` is gone (D3); the query groups by element type, buttons first |
| A4 | [`RibbonLayoutContractTests.cs:238`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:238) | `btnCustomStylesEdit|GetEnabled`, then `styN|-` | Delete the `btnCustomStylesEdit` entry (D3); change all 20 `styN|-` to `styN|GetCustomStyleRowEnabled` |
| A4 | [`RibbonLayoutContractTests.cs:557`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:557) and [`GanttRibbonXmlTests.cs:165`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:165) | menu children `[sty1..sty20, sepThemeStyles, btnCustomStylesEdit]` | `[sty1..sty20]` (D3) |
| A4 | [`RibbonLayoutContractTests.cs:566`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:566) and [`GanttRibbonXmlTests.cs:176`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:176) | every style row has `Assert.Null(getEnabled)` | `Assert.Equal("GetCustomStyleRowEnabled", ...)` |
| A4 | [`RibbonLayoutContractTests.cs:77`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:77) | `ExpectedCommandIds` contains `btnCustomStylesEdit` | Delete the entry (D3); the count returns to its pre-error 99 |
| A4 | [`GanttRibbonXmlTests.Callbacks.cs:179`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.Callbacks.cs:179) | `Ribbon_declares_getEnabled_on_each_control_exactly_once` lists `CustomStylesEdit` | Delete the id (D3); `MarginSetup` stays (it still declares one gate, with a new callback name) |
| A4 | [`RibbonStateSnapshotTests.cs:391`](../tests/GanttCreator.AddIn.Tests/RibbonStateSnapshotTests.cs:391) | asserts `CustomStylesEdit` disabled | Delete the assertion with the id |
| A4 | [`GanttRibbonXmlTests.cs:179`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:179) | finds the edit row and pins its `onAction`/`getImage`/`getEnabled` | Delete the block with the row |
| A5 | [`GanttRibbonXmlTests.cs:525`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:525) (the pin at `:460`-`:584`) | button order `Warnings`, `DuplicateChart`, `RepairConfig`, `ValidateSheet` | Remove `DuplicateChart` from between `Warnings` and `RepairConfig`; insert it after `ValidateSheet` (document order after the move) |
| A5 | [`GanttRibbonXmlTests.cs:215`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:215) | group has 3 children; stack has 4 rows | group has 4 children in order `spbRefresh`, `boxSheetStack`, `spbFix`, `btnDuplicateChart`; stack has 3; Duplicate carries `size="large"` |

#### B6 - the new 32 px page glyphs are referenced, by name

The checker builds `$referenced` from three sources only: controls declaring `getImage="GetGlyph"` resolved through the catalogue, catalogue `internal const string` slugs at 16 px, and the hard-coded `$primaryGlyphs` list at 32 px ([`check-ribbon-glyphs.ps1:294`](../scripts/check-ribbon-glyphs.ps1:294) through `:358`). It has no list fed by the generator's `$stateGlyphs`. Revision 1's claim that the state list verified the new slugs was false.

Two edits, in two commits:

- **A2 (increment 3):** add `page-portrait`, `page-landscape`, `slide-16x9`, `slide-4x3` and `scaling` to `$primaryGlyphs` in [`check-ribbon-glyphs.ps1:334`](../scripts/check-ribbon-glyphs.ps1:334), and add a self-test that a 32 px asset present on disk but absent from the referenced set is reported as an orphan. This is the review's own smallest correction.
- **A7 (increment 7):** delete `$primaryGlyphs` and take the referenced set from `scripts/ribbon-glyph-manifest.json`. The A7 commit records a one-time equality check - manifest `|32` slugs (28) equal the old list (10 `$primaryGlyphs` + 14 catalogue 32 px slugs + the 4 page/slide slugs) - and the permanent invariant is `manifest == XML/catalogue-derived set`.

### R2.3 Non-blocking findings in detail

- **N1.** `SizeGlyphSlug` is now `internal static string SizeGlyphSlug(SizePreset? preset)` and `GetSizeImage` gains an internal overload `internal static object? GetSizeImage(IRibbonControl? control, RibbonStateService stateService, Func<string?, object?> resolve)`, mirroring [`GanttRibbon.Callbacks.cs:166`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:166). Tests assert the slug without decoding a picture.
- **N2.** The five sentences in [`PageSetupRequest.cs:67`](../src/GanttCreator.AddIn/PageSetupRequest.cs:67), `:84`, `:96`, `:107`, `:113` stay exactly as they are. `PageSetupForm.OkButton_Click` sets `"Error: " + message` (and `"Error: invalid page setup."` when the message is null). New test `The_warning_states_the_word_error_before_the_reason` asserts the visible label starts with `Error: `. No existing test asserts that label's text ([`PageSetupFormTests.cs`](../tests/GanttCreator.AddIn.Tests/PageSetupFormTests.cs) finds it by `Name` only).
- **N3.** §A7.1 gains a source-status table. Each "industry" claim is marked either *convention, no primary source cited here* or *owner ruling with date*. The PowerPoint row states that `#E2665C` is Kroll Punch, a Kroll secondary used as an approximation, not a Microsoft brand hex; D5 approved it as a written exception.
- **N4.** The exception set is four pairs, all at 32 px: `remove`, `critical-span`, `critical-milestone`, `send-to-powerpoint`. The padlock states are 16 px single-colour and are not exceptions. The manifest carries `exception` and `reason` per asset, so the count cannot drift from the audit again.
- **N5.** `btnWarnings` is 16 px ([`gen-ribbon-glyphs.ps1:389`](../scripts/gen-ribbon-glyphs.ps1:389)) and lies outside the recolour. The warning triangle plus the exclamation carries the meaning; no amber is claimed and no rule is contradicted.
- **N6.** §A7.4 `-Verify` mode. `verify-quick.ps1:112` keeps the fast ink/orphan run; `scripts/verify.ps1` passes `-Verify`. The output line `verify: 114/114 byte-identical` is recorded in the work item.
- **N7.** `scripts/ribbon-glyph-manifest.json`. The manifest contract is PowerShell-only; `RibbonGlyphAssetsTests` keeps the in-process existence check and does not read the file, so no test depends on repository-relative path resolution.
- **N8.** The `MarginSetup` arm is removed from [`RibbonState.cs:409`](../src/GanttCreator.AddIn/RibbonState.cs:409) with the three assertions named in B5. The corrected statement is: the container id is still consulted, through `GetMarginEnabled`'s `GetEnabled(MarginSplit)`; the primary id is not consulted by any XML gate after A1 and is therefore removed rather than left as a dead answer.
- **N9.** The five facts are named with new expected values in §A4.
- **N10.** §A6 names the three command-level gates.

### R2.4 What revision 2 does not change

A1's disable scope, A2's `GetSizeImage` on the primary, A3's 32 px correction, A5's promotion of Duplicate, A6's Excel-aligned shape (a single grouped page, per D4) and A7's "generator draws, manifest records, gate verifies" architecture all stand. What changed in revision 2 is the ink scope, the reference mechanism, the empty-state mechanism and the pinned test list. D1-D7 have since been ruled by the owner.

---

## Owner rulings (2026-12-08)

The owner has ruled on D1-D7. Each ruling is recorded in the owner's terms first, then its implementation consequence. Sections that a ruling changes are updated in place; no old decision is left standing next to its ruling.

| # | Ruling (owner's terms) | Implementation consequence |
|---|---|---|
| D1 | The **whole** margin split is disabled when the size is Custom - primary and arrow together. A menu the user cannot act on is dead weight. The Size split remains the escape from custom size. | A1 applies as written: both `spbMargin` and `btnMarginSetup` carry `GetMarginEnabled`, and the `MarginSetup` state arm is deleted. The "primary only" alternative is closed. |
| D2 | With zero custom styles, row 1 shows **`None`** - the same word the previous custom-style drop-down used as its fallback. Not a new phrase. | A4 drops the `No custom styles yet` sentence. Row 1 is always visible on the chart arm and always reads `None`; `GetCustomStyleRowLabel` gains no index-0 branch because the existing projection already returns `None` at index 0 (F16). The zero-style state is carried by disablement and by rows 2-20 being hidden. |
| D3 | Remove `btnCustomStylesEdit`. This is **not** a retention exception and **not** a feature being removed: the split's primary button already carries that command, and `btnCustomStylesEdit` was added **in error in the previous run**, duplicating it. | Recorded as a correction to a defect introduced in the R5.27 increment-4 work, not as a sanctioned command retirement. The retention contract returns to its pre-error value for that id and is re-pinned: 99 commands and 112 gate-map entries are the corrected baseline, not a reduction from 100/113. A4's removal is unconditional, and the "D3 = keep" branches are deleted from A3, A4, §B, §C, §D.1, §E and §G. |
| D4 | Page setup form: a **single page with grouped sections**, not tabs, because there are currently only two settings to change. Still align it with Microsoft's Page Setup dialog in vocabulary, label alignment, group framing, and OK/Cancel/Esc behaviour; drop the tab structure, the header/footer and sheet sections, and the preview. | A6 is rewritten: two `GroupBox` sections on one page, the section contract drives initial focus rather than a selected tab, and there is no preview panel and no `PagePreviewPanel.cs`. |
| D5 | Icon colours approved as the plan states: industry standard wins where one genuinely exists (Refresh green, destructive red), otherwise Kroll Blue / Kroll Green within the closed approved-pairing set, Punch red only for the four destructive/blocked icons named in the plan as a written exception, no tertiary colours, and never the critical/planned/as-built activity colours. | A7 applies as written. The `semantic-red` pair stays a written exception limited to `remove\|32`, `critical-span\|32`, `critical-milestone\|32` and `send-to-powerpoint\|32`; the closed pair set and the no-entity-colour rule stand. |
| D6 | Page presets: keep the existing four presets exactly as they are, and give **each** preset its own custom icon. Do not add Letter, Legal or A5. | A2 applies as written: `page-portrait`, `page-landscape`, `slide-16x9` and `slide-4x3`, with `scaling` reused for `Custom`. No new `SizePreset` key, menu row or schema value is added, and the Letter/Legal/A5 question is closed. |
| D7 | Theme icon geometry: serve the theme glyph at the correct size first, and only redesign the artwork if a live Excel review still reads poorly. | A3 applies as written: the catalogue and generator move to 32 px and the 32 px pair is added. A geometry redesign is deferred until the live review rejects the correctly-sized Lucide palette. |

---

## 0. Evidence ledger

### 0.1 Facts read from the repository

| # | Fact | Evidence |
|---|---|---|
| F1 | The shipped contract is 100 command ids, 46 distinct `onAction`, 2 `onChange`, 113 gate-map entries, 13 splits, 8 groups, 20 style rows, 0 galleries. | [`RibbonLayoutContractTests.cs:32`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:32), `:120`, `:182`, `:193`, `:297`, `:535`, `:570`; [`R5.27-ribbon-layout-reshape.md:523`](../docs/work-items/R5.27-ribbon-layout-reshape.md:523) |
| F2 | The only size presets in the product are `A4Portrait`, `A4Landscape`, `Presentation16x9`, `Presentation4x3`, plus the runtime `Custom` key. There is no Letter, Legal, A3 or A5 preset. | [`SizePreset.cs:65`](../src/GanttCreator.Core/SizePreset.cs:65) through `:98`, `:100`; [`RibbonControlIds.cs:417`](../src/GanttCreator.AddIn/RibbonControlIds.cs:417) |
| F3 | The Size split is `spbSize` with a child `button` `btnSizeSetup`; the primary carries `getImage="GetGlyph"`, `getLabel="GetSizeCaptionLabel"` and `onAction="OnPageSetupClick"`. The `splitButton` itself carries no image attribute. | [`Ribbon.xml:275`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:275), `:276` |
| F4 | The Theme split is `spbThemeSettings` (`size="large"`); `btnCustomStylesEdit` is a **menu child** of `mnuThemeSettings`, after `sepThemeStyles` - not a sibling in `boxFormatTheme`. | [`Ribbon.xml:177`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:177), `:200`, `:201` |
| F5 | The theme glyph is catalogued at **16 px** while its split is large; the generator writes only the 16 px pair and the Resources folder contains only `theme-settings-{light,dark}-16.png`. | [`RibbonGlyphCatalog.g.cs:99`](../src/GanttCreator.AddIn/RibbonGlyphCatalog.g.cs:99); [`gen-ribbon-glyphs.ps1:372`](../scripts/gen-ribbon-glyphs.ps1:372); Resources listing |
| F6 | The twenty `styN` rows are hidden unless exactly one style-key row is selected **and** at least one user-created style exists. `IsCustomStyleMenuAvailable` reads `CustomStyleOptions is { Count: > 0 }`. | [`RibbonState.cs:438`](../src/GanttCreator.AddIn/RibbonState.cs:438); [`GanttRibbon.Callbacks.cs:1466`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1466); [`GanttRibbon.Callbacks.cs:1502`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1502) |
| F7 | The margin split container and its primary use `getEnabled="GetEnabled"` (the shared chart arm). The four margin rows use `getEnabled="GetMarginEnabled"`, which is `GetEnabled(MarginSplit) && !IsCustomSize`. The primary therefore stays live in custom-size mode, by a recorded ruling; D1 reverses that. | [`Ribbon.xml:293`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:293), `:296`, `:300`; [`GanttRibbon.Callbacks.cs:1596`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1596); [`GanttRibbonChartTests.cs:570`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:570) |
| F8 | The architecture document states "every split container carries the same gate as its primary." | [`02-ARCHITECTURE.md:317`](../docs/02-ARCHITECTURE.md:317) |
| F9 | `btnDuplicateChart` has no `size` attribute and is the fourth child of the vertical `boxSheetStack`. The Sheet group has exactly three children: Refresh split, stack, Fix split. | [`Ribbon.xml:342`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:342), `:353`; [`GanttRibbonXmlTests.cs:214`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:214), `:231` |
| F10 | The Page setup form is a fixed 392x280 dialog with absolute-positioned controls, left labels, `AutoScaleMode.Dpi`, a bottom OK/Cancel panel, no tabs, no group boxes, no preview and no Print. Its fields are Output size, Custom width, Page margin, Custom margin, the custom-size hint, Measured height, OK/Cancel. | [`PageSetupForm.cs:27`](../src/GanttCreator.AddIn/PageSetupForm.cs:27), `:75`, `:92`, `:226`, `:235` |
| F11 | The form tests find controls by `Name` (`sizeCombo`, `widthNumeric`, `marginCombo`, `marginNumeric`, `marginHint`, `heightValue`, `okButton`, `cancelButton`) and invoke the private `OkButton_Click` by reflection. | [`PageSetupFormTests.cs:33`](../tests/GanttCreator.AddIn.Tests/PageSetupFormTests.cs:33), `:241` |
| F12 | The glyph generator draws every glyph with one stroke colour per palette (light `#1F1F1F`, dark `#F2F2F2`), item by item through one pen, and emits no colour metadata. The checker compares an alpha-weighted mean to that one stroke. | [`gen-ribbon-glyphs.ps1:60`](../scripts/gen-ribbon-glyphs.ps1:60), `:64`, `:495`; [`check-ribbon-glyphs.ps1:59`](../scripts/check-ribbon-glyphs.ps1:59), `:109`, `:130` |
| F13 | The Resources folder holds 106 themed PNGs (53 slug/size pairs x 2 palettes). | Resources listing; generator tables [`gen-ribbon-glyphs.ps1:341`](../scripts/gen-ribbon-glyphs.ps1:341), `:399` |
| F14 | The date splits named in the brief were reverted in increment 3; there is no date `splitButton` anywhere in `boxChartDates`. | [`Ribbon.xml:222`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:222), `:227`; [`GanttRibbonXmlTests.cs:477`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:477) |
| F15 | `SetPreset`, `SetCustomSizeMode` and `ApplyPageSetup` all call `Invalidate()`, so a preset-driven glyph is re-queried after every owning change. | [`RibbonStateService.cs:1442`](../src/GanttCreator.AddIn/RibbonStateService.cs:1442), `:1470`; [`RibbonStateService.State.cs:702`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:702) |
| F16 | `GetCustomStyleCount()` always includes the leading `None` clear item: zero user styles returns 1, and item 0 is `None` in both id and label. The item-label projection is `None` at index 0 regardless of style count. | [`CustomStyleRibbonTests.cs:175`](../tests/GanttCreator.AddIn.Tests/CustomStyleRibbonTests.cs:175), `:207`, `:223`, `:243`; [`RibbonStateService.State.cs:1985`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:1985) |
| F17 | The glyph checker's referenced set has three sources only: controls declaring `getImage="GetGlyph"` resolved through the catalogue, catalogue `internal const string` slugs at 16 px, and the hard-coded `$primaryGlyphs` list at 32 px. No generator-fed state list exists. | [`check-ribbon-glyphs.ps1:294`](../scripts/check-ribbon-glyphs.ps1:294), `:314`, `:334`, `:361` |
| F18 | The Split/Margin tests pin the XML attributes: `sizeSplit` and `marginSplit` both assert `GetEnabled` today, and `sizePrimary` asserts `getImage="GetGlyph"`. | [`GanttRibbonChartTests.cs:202`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:202), `:207`, `:228`, `:233` |
| F19 | The ordered gated pin lists buttons in document order; today `Warnings`, `DuplicateChart`, `RepairConfig`, `ValidateSheet`. | [`GanttRibbonXmlTests.cs:471`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:471) through `:584`; `DuplicateChart` at `:525` |
| F20 | `Ribbon_declares_getEnabled_on_each_control_exactly_once` names `MarginSetup` and `CustomStylesEdit`; it asserts a count of one, not a callback name. | [`GanttRibbonXmlTests.Callbacks.cs:160`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.Callbacks.cs:160), `:179`, `:188` |
| F21 | No Page setup refusal sentence begins with `Error:`; the five sentences are "No page setup values were supplied.", "Unknown page size '...'.", "The custom width must be a number in centimetres.", "Unknown page margin '...'.", "The custom margin must be a number in centimetres." | [`PageSetupRequest.cs:67`](../src/GanttCreator.AddIn/PageSetupRequest.cs:67), `:84`, `:96`, `:107`, `:113`; [`PageSetupForm.cs:366`](../src/GanttCreator.AddIn/PageSetupForm.cs:366) |
| F22 | The callback-signature table already requires `getImage` to be `object(IRibbonControl)` for every element, and has no `menuSeparator` rule. | [`RibbonCallbackSignatureTests.cs:59`](../tests/GanttCreator.AddIn.Tests/RibbonCallbackSignatureTests.cs:59) |
| F23 | `CustomStylesEdit` has eleven source/test/generator sites: the constant, the generated catalogue, the state arm, `ExpectedCommandIds`, the gate map, both menu-children pins, the row-shape pin, the ordered gated pin, the exactly-once pin, the snapshot pin and the generator table. | [`RibbonControlIds.cs:463`](../src/GanttCreator.AddIn/RibbonControlIds.cs:463); [`RibbonGlyphCatalog.g.cs:100`](../src/GanttCreator.AddIn/RibbonGlyphCatalog.g.cs:100); [`RibbonState.cs:420`](../src/GanttCreator.AddIn/RibbonState.cs:420); [`RibbonLayoutContractTests.cs:77`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:77), `:238`, `:557`, `:561`; [`GanttRibbonXmlTests.cs:165`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:165), `:170`, `:180`, `:499`; [`RibbonStateSnapshotTests.cs:391`](../tests/GanttCreator.AddIn.Tests/RibbonStateSnapshotTests.cs:391); [`GanttRibbonXmlTests.Callbacks.cs:179`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.Callbacks.cs:179); [`gen-ribbon-glyphs.ps1:376`](../scripts/gen-ribbon-glyphs.ps1:376) |
| F24 | `MarginSetup` is asserted by three state tests and named once in the exactly-once pin. | [`RibbonStateGateTests.cs:236`](../tests/GanttCreator.AddIn.Tests/RibbonStateGateTests.cs:236); [`RibbonStateSnapshotTests.cs:399`](../tests/GanttCreator.AddIn.Tests/RibbonStateSnapshotTests.cs:399); [`GanttRibbonChartTests.cs:585`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:585) |
| F25 | After the plan the asset set is 57 pairs / 114 PNGs: 28 pairs at 32 px, 29 at 16 px. 12 files are new, 4 are deleted, 56 are recoloured and 58 (all 16 px) are untouched. | Arithmetic over F13 plus the deltas in §A2, §A3, §A4 and §A5; table A and table B in §A7.2 |
| F26 | `verify-quick.ps1` runs `check-ribbon-glyphs.ps1`; the generator has no verification mode. | [`verify-quick.ps1:112`](../scripts/verify-quick.ps1:112); [`gen-ribbon-glyphs.ps1:37`](../scripts/gen-ribbon-glyphs.ps1:37) |

### 0.2 Inferences

| # | Inference | Why it is not a fact |
|---|---|---|
| I1 | Excel honours `getImage` on the **child `button`** of a `splitButton`, not on the container. | The schema has no image slot on `splitButton` (F-M1); that Excel renders the existing split primaries' glyphs is observed from the owner's screenshots and every shipped split. No live experiment was run in this planning session. |
| I2 | The Office large/small image convention is 32x32 / 16x16 at 96 dpi, with scaling artefacts when the supplied image is the wrong size. | Microsoft documents this for the Windows Ribbon framework (F-M6); the Office `customUI` pages read here state the callback type but not pixel sizes. Corroborated by this repository's 16/32 convention. |
| I3 | The theme glyph looks low-fidelity because a 16 px raster is upscaled into a 32 px large slot: at the 24-unit view box, stroke 2 becomes 1.33 px and the 0.5-radius dots become 0.33 px, then Excel scales the whole image about 2x. | Geometry is factual; the visual attribution to upscaling is an inference from the screenshot plus F5. |
| I4 | The conventional Office group height is three small rows, so a four-control vertical stack is already at or over the budget. | The Office `customUI` schema does not state a row count; this is the built-in-ribbon convention. |
| I5 | Dark-theme legibility requires using the lighter member of an approved pair as the primary stroke, because Kroll Blue on a black ribbon is too low-contrast. | Contrast is calculable; the role-swap rule is a proposal, not a documented Office rule. |
| I6 | Removing the redundant "Custom styles..." row loses no capability because the split primary runs the same `OnThemeSettingsClick`. | The command remains; discoverability changes are a judgement. |
| I7 | A workbook with zero custom styles currently shows only the edit row in the theme menu. | Depends on the owner's workbook contents, which the repository cannot show; the predicate at F6 makes it the only possible visible row in that state. |
| I8 | A pixel produced by overlapping antialiased strokes is a convex combination of the two stroke RGB values when both are opaque, and keeps the stroke RGB when blended with transparency. | Follows from source-over compositing in RGB space; the gate is written to accept the segment rather than to rely on this exact model. |
| I9 | Row-level `getEnabled` on `styN` is re-queried on the same invalidation that already drives the shipped `getVisible` on those rows. | Both are control-state getters on the same rows; the shipped `getVisible` already depends on that cadence. The live gate checks the pressed/invalidated state. |

### 0.3 Proposals

All of §A, §C and §D is proposal. D1-D7 are no longer proposals: they were ruled by the owner on 2026-12-08 (see [Owner rulings (2026-12-08)](#owner-rulings-2026-12-08)). The headline proposals are: size glyph driven by a new `GetSizeImage` callback on the primary; theme glyph served at 32 px; the theme menu's row 1 always visible and always reading `None` with enablement carrying the empty state; whole-of-split margin disable; Duplicate chart promoted to a large direct group child; a single-page, Excel-shaped Page setup form with grouped sections; and a scoped two-tone Kroll colour model on the 32 px assets only, enforced by the generator manifest and the glyph gate.

### 0.4 Unknowns

| # | Unknown | Why it matters |
|---|---|---|
| U1 | Whether the current four-control vertical `boxSheetStack` already clips. | The live render was not measured; the owner's screenshot shows the control, so it may be laying out across columns. |
| U2 | Whether the Sheet group at four large columns overflows at 1366 px, 1920 px and 2560 px. | Custom groups do not resize themselves (F-M5); the tab overflows instead. |
| U3 | Whether the 32 px native theme palette glyph is visually acceptable, or needs a simpler geometry. | The size defect is provable; "still too busy" is an owner eye call, and D7 ruled that the redesign happens only after the live review rejects the correctly-sized glyph. |
| U4 | Whether Microsoft's own Office icon colours should override the Kroll assignment where they disagree. | Closed by D5: industry standard wins where one genuinely exists, otherwise the Kroll pairs, with Punch only as the four written exceptions. |
| U5 | Whether the owner's workbook has zero custom styles or merely no eligible selection. | D2 puts `None` on row 1 in both states, so the distinction is carried by row enablement and by rows 2-20 being hidden; the live gate should still record which one the owner saw. |
| U6 | Whether Excel re-queries a row's `getEnabled` while the theme menu is open, as opposed to on the next invalidation. | The rows' `getVisible` already relies on the invalidation cadence (I9); if the menu paints a stale enablement until reopened, that is a live observation to record, not a design blocker. |

Closed by this revision: the former U1 and U2 (whether a `getTitle` separator re-queries and whether a separator-only menu opens) are no longer relied on, because no titled separator and no separator-only state exists (B4). The former U9 (dynamic `menuSeparator` visibility) is likewise unused.

### 0.5 Microsoft primary sources used

| Ref | Source | What it establishes |
|---|---|---|
| F-M1 | [SplitButton Class (Office2010 CustomUI)](https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.splitbutton?view=openxml-3.0.1) | `CT_SplitButton`: children `button`/`toggleButton` + `menu`; attributes include `size`, `getSize`, `getEnabled`, `id`, `visible`, `keytip`, `showLabel`; **no `image`/`getImage`**. |
| F-M2 | [Customizing the 2007 Office Fluent Ribbon, Part 2](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2007/aa338199(v=office.12)) | `splitButton` children: exactly one `button` or `toggleButton` before the menu, and exactly one `menu`. `menu` children include `menuSeparator` but **not `labelControl`**. |
| F-M3 | [MenuWithTitle Class](https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.menuwithtitle?view=openxml-3.0.1) | The 2009/07 `menu` child set is `control`, `button`, `checkBox`, `gallery`, `toggleButton`, `menuSeparator`, `splitButton`, `menu`, `dynamicMenu`; no `labelControl`. |
| F-M4 | [MenuSeparator Class](https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.menuseparator?view=openxml-3.0.1) | `title` / `getTitle` are the supported text attributes. Documented, but not relied on by this plan. |
| F-M5 | [Customizing the 2007 Office Fluent Ribbon, Part 3](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2007/aa722523(v=office.12)) | `getTitle` displays text **instead of** a horizontal line; `getVisible` is ignored on `ButtonGroup` and `Separator`; custom groups do not resize themselves; `getImage` returns `IPictureDisp`. |
| F-M6 | [Specifying Ribbon Image Resources](https://learn.microsoft.com/windows/win32/windowsribbon/windowsribbon-imageformats) | At 96 dpi large images are 32x32 and small images 16x16; scaling an exact-size mismatch produces artefacts. (Windows Ribbon framework; applied to Office as I2.) |

### 0.6 Corrections where the brief and the files disagree

1. **Letter, Legal, A3 and A5 do not exist.** The product catalogue has four fixed presets and `Custom` (F2). The plan enumerates those four and treats the others as a separate scope question (D6).
2. **There are no date splits to revisit.** The owner's earlier "live arrow beside a disabled primary" ruling applied to the increment-2 date splits, which were reverted (F14). Only the general rule is applied, in A1.
3. **`Custom styles...` is a menu child, not a sibling.** It sits inside `mnuThemeSettings`, after `sepThemeStyles` (F4).
4. **The theme icon is not "over-scaled content drawn at 32 px".** It is a 16 px catalogue entry in a large split (F5); the 32 px slot upscales it.
5. **`btnCustomStylesEdit` is not an extra sibling control.** It is the last menu row and repeats the primary's command (F4).
6. **The zero-style state cannot be "all rows hidden" while a count includes `None`.** Revision 2 keys the rule on `CustomStyleOptions` (F16) and targets one visible disabled row.
7. **The gate cannot require both colours in every asset.** The audit marks 29 pairs as single-colour and outside the recolour (F12, §A7.2 table B); the gate classifies ink per asset instead.
8. **"Error:" is not in the current messages.** The prefix is added at display time (F21).

---

## A. Item-by-item design

### A1 - Disable the margin split when custom size disables the margin presets

**Current state (fact).** `spbMargin` and `btnMarginSetup` use `GetEnabled` (shared chart arm only); the four rows use `GetMarginEnabled`, which is `GetEnabled(MarginSplit) && !IsCustomSize` (F7). In custom mode the primary stays live and the arrow opens a menu whose four rows are all disabled. `Custom_mode_disables_the_margin_presets_and_keeps_the_primary_live` pins that behaviour.

**Target.** In custom-size mode the whole `spbMargin` control - primary and arrow - is disabled. The Size split remains live and is the escape path: its menu still offers the four fixed presets and its primary still opens the Page setup form.

**Smallest diff.**

- `Ribbon.xml`: change only two attribute values:
  - `spbMargin getEnabled="GetMarginEnabled"` (was `GetEnabled`);
  - `btnMarginSetup getEnabled="GetMarginEnabled"` (was `GetEnabled`).
- `RibbonState.cs`: delete `or RibbonControlIds.MarginSetup` from the Size/Margin arm ([`RibbonState.cs:409`](../src/GanttCreator.AddIn/RibbonState.cs:409) through `:413`). After this change no XML control binds `GetEnabled` for the primary; `GetMarginEnabled` composes `GetEnabled(MarginSplit)`, which stays in the table. Keeping a dead arm would make the table claim a consumer it does not have (N8).
- No change to the four row gates.

**Must not change.** The Size split and primary gates; the margin row gates; the caption projections; `OnPageSetupClick` routing; `ApplyPageSetup` as the single writer; the command/gate/split counts.

**Acceptance tests.**

- `RibbonLayoutContractTests.ExpectedGateMap`: two entries become `spbMargin|GetMarginEnabled` ([`RibbonLayoutContractTests.cs:288`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:288)) and `btnMarginSetup|GetMarginEnabled` (`:257`); count stays 113.
- [`GanttRibbonChartTests.cs:228`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:228): `GetEnabled` -> `GetMarginEnabled` (B5.1).
- Replace `Custom_mode_disables_the_margin_presets_and_keeps_the_primary_live` ([`GanttRibbonChartTests.cs:570`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:570)) with `Custom_mode_disables_the_whole_margin_split_and_keeps_the_size_split_live`: fixed preset -> `GanttRibbon.GetMarginEnabled(null, service)` is true, custom -> false; in both states `GetEnabled(SizeSplit)` and `GetEnabled(SizeSetup)` are true; the XML container and primary both read `GetMarginEnabled`.
- Extend `Margin_and_width_gates_are_disabled_when_the_active_sheet_is_not_the_gantt_sheet` ([`RibbonStateGateTests.cs:222`](../tests/GanttCreator.AddIn.Tests/RibbonStateGateTests.cs:222)) to assert `GetMarginEnabled` false off the Gantt sheet; delete its `MarginSetup` line at `:236` with the arm.
- Delete [`RibbonStateSnapshotTests.cs:399`](../tests/GanttCreator.AddIn.Tests/RibbonStateSnapshotTests.cs:399) with the arm.
- Positive test for the composed predicate: `The_margin_gate_is_false_in_custom_size_and_true_for_a_fixed_preset` builds `SheetInitialised = true`, `ActiveSheetIsGanttSheet = true`, `IsCustomSize = true` and asserts false, then the same state with `IsCustomSize = false` and asserts true. This is the gate-predicate equivalent of the `if (bad) { error }` rule and ships in the same commit.

**Rejected alternative.** Disabling the primary only and leaving the arrow live would preserve the "escape path", but it opens a menu of four dead rows and contradicts [`02-ARCHITECTURE.md:317`](../docs/02-ARCHITECTURE.md:317). D1 ruled against it: the whole split is disabled, and the Size split is the escape.

**Applied without a ruling.** The rule "a split container carries the same gate as its primary" is already stated in the architecture document (F8); revision 1's D8 asked the owner to codify it. That is dropped (D8 removed), and the rule is applied here.

### A2 - Size glyph follows the selected preset

**Current state (fact).** `btnSizeSetup` carries `getImage="GetGlyph"` on the child button (F3); the catalogue maps it to `scaling` at 32 px ([`RibbonGlyphCatalog.g.cs:102`](../src/GanttCreator.AddIn/RibbonGlyphCatalog.g.cs:102)). The glyph is therefore static while the label changes.

**Legal placement (verified).** `CT_SplitButton` has no `image`/`getImage` attribute; its face comes from the primary `button` child (F-M1, F-M2). The current XML already puts the image on that child, and Excel honours it (I1). Therefore the smallest legal diff is to change the callback value on `btnSizeSetup`; `getImage` on `spbSize` is not legal and must not be attempted.

**Target.** The primary serves one 32 px glyph per stored preset:

| Preset key | Caption | New glyph slug | Orientation |
|---|---|---|---|
| `A4Portrait` | `A4 (portrait)` | `page-portrait` | upright page |
| `A4Landscape` | `A4 (landscape)` | `page-landscape` | sideways page |
| `Presentation16x9` | `Presentation 16:9` | `slide-16x9` | wide slide frame |
| `Presentation4x3` | `Presentation 4:3` | `slide-4x3` | squarer slide frame |
| `Custom` | `Custom` | `scaling` (reused) | resize/page arrows |
| unknown/null | `A4 (portrait)` caption | `page-portrait` (safe fallback) | upright |

The four fixed presets are the only ones that exist (F2). Letter, Legal, A3 and A5 are **not** current presets and are not added (D6 ruled). Each of the four gets its own icon as D6 requires; `Custom` reuses `scaling`.

**Smallest diff.**

- `Ribbon.xml`: `btnSizeSetup getImage="GetSizeImage"`; no attribute on `spbSize`; no menu-row image.
- `GanttRibbon.Callbacks.cs`: add `public object? GetSizeImage(IRibbonControl control)`; `internal static object? GetSizeImage(IRibbonControl? control, RibbonStateService stateService)`; `internal static string SizeGlyphSlug(SizePreset? preset)`; and the resolver overload `internal static object? GetSizeImage(IRibbonControl? control, RibbonStateService stateService, Func<string?, object?> resolve)` mirroring [`GetGlyph(IRibbonControl?, Func<string?, object?>)`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:166) (N1). The public callback reads the stored preset through `RibbonGetter.Read`, maps it with `SizeGlyphSlug`, and calls `RibbonGlyphAssets.ForState(slug, 32)`. It never throws; null and unknown preset fall back to `page-portrait`.
- `gen-ribbon-glyphs.ps1`:
  - remove `btnSizeSetup` from `$controlGlyphs` (otherwise the XML/catalogue agreement test fails);
  - add `page-portrait`, `page-landscape`, `slide-16x9`, `slide-4x3` geometry;
  - add `page-portrait|32`, `page-landscape|32`, `slide-16x9|32`, `slide-4x3|32` **and** `scaling|32` to `$stateGlyphs` (the last keeps the reused Custom glyph referenced once `btnSizeSetup` leaves the catalogue).
- `check-ribbon-glyphs.ps1`: add `GetSizeImage` to `$dynamicCallbacks`; add the four new slugs plus `scaling` to `$primaryGlyphs`; add a self-test that a 32 px asset present on disk but absent from the referenced set is reported as an orphan (B6).
- No state-service change: `Invalidate()` already runs after `SetPreset`, `SetCustomSizeMode` and `ApplyPageSetup` (F15).

**Must not change.** `getLabel="GetSizeCaptionLabel"`, `onAction="OnPageSetupClick"`, the menu rows, the split size, the four preset ids, the `SizeCustom` routing, and the no-picture rule for menu rows.

**Acceptance tests.**

- New `GetSizeImage_maps_each_preset_to_its_orientation_glyph`: call `GanttRibbon.SizeGlyphSlug` for all four presets and for `Custom`; assert null/unknown fall back to `page-portrait`; then call the resolver overload with a fake resolver and assert it receives the slug (N1 seam).
- Update `The_size_and_margin_primaries_carry_a_glyph_and_every_menu_row_carries_no_picture` ([`RibbonGlyphAssetsTests.cs:187`](../tests/GanttCreator.AddIn.Tests/RibbonGlyphAssetsTests.cs:187)): Size expects `GetSizeImage`, Margin keeps `GetGlyph`; menu rows still expect no picture.
- Update [`GanttRibbonChartTests.cs:207`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:207) from `GetGlyph` to `GetSizeImage`.
- New anti-class test `Every_large_split_primary_serves_a_32px_glyph`: walk every `splitButton[@size='large']` primary `button`, consider only those whose `getImage` is `GetGlyph` (the add-entity primaries use `GetAddEntityPrimaryImage` and are covered by their own tests), resolve the id through the catalogue, and assert size 32. The positive control calls the same helper with a fake lookup returning 16 and asserts the violation names the id.
- Glyph gate: the four new pairs plus `scaling|32` are referenced; no orphan; self-test passes.
- Live: selecting A4 landscape updates the face without reopening the form or restarting Excel.

**Cost.** 8 new PNGs (4 slugs x 2 palettes), 1 public callback, 2 internal seams, 1 generator table change, 2 checker changes, 2 test edits, 1 new test, 1 anti-class test. Command/gate/split counts unchanged.

### A3 - Theme settings icon size and quality

**Current state (diagnosed, not guessed).** The catalogue entry is `["btnThemeSettings"] = new Entry("theme-settings", 16)` (F5). The split is `size="large"` ([`Ribbon.xml:177`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:177)). The generator agrees (`btnThemeSettings = @{ Glyph = 'theme-settings'; Size = 16 }`). Only the 16 px pair exists. The Lucide palette geometry is a 24-unit view box with stroke 2; at 16 px that is 1.33 px of stroke, and the four 0.5-radius dots become 0.33 px. Excel then stretches the 16 px image into the large slot. This is a **catalogue size defect**, not a colour defect and not an over-scaled 32 px source.

**Target.** `theme-settings` is served at 32 px for the large primary and remains 16 px for the menu row while that row exists. D7 ruled: serve the correct size first, and redesign the artwork only if the live Excel review still reads poorly. Any such redesign would be a simpler Lucide geometry at the same slug and size, not a stroke-width hack.

**Smallest diff.**

- `RibbonGlyphCatalog.g.cs` is generated: change the generator entry to 32 and regenerate. The hand-edit is forbidden by the file header.
- `gen-ribbon-glyphs.ps1`: `btnThemeSettings` size 16 -> 32; `btnCustomStylesEdit` stays 16. The shared slug now emits both 16 and 32 pairs.
- Resources: add `theme-settings-{light,dark}-32.png` (2 PNGs). Do not delete the 16 pair while the menu row exists.
- No XML change; no callback change; no state change.

**Must not change.** The slug, the `GetGlyph` mapping, the label/supertip, the large split, the menu row's 16 px picture.

**Acceptance tests.**

- Existing `Every_catalogued_control_has_both_palettes_at_its_declared_size` ([`RibbonGlyphAssetsTests.cs:52`](../tests/GanttCreator.AddIn.Tests/RibbonGlyphAssetsTests.cs:52)) covers the new pair automatically.
- The new `Every_large_split_primary_serves_a_32px_glyph` test from A2 covers the defect class, including this control.
- Glyph gate: both theme pairs exist; no orphan.
- Live: visual review of the 32 px palette glyph on light and dark Office themes at 100/150/200 % DPI.

**Interaction with A4.** D3 removes `btnCustomStylesEdit`, so the 16 px theme pair becomes unreferenced when A4 lands and must be deleted in that commit, or the orphan gate fails. The 32 px pair then becomes the only pair. A3 ships first and is correct in both states.

### A4 - Theme settings menu becomes the custom-style list

**Current XML shape (fact).** `mnuThemeSettings` children, in order: `sty1` ... `sty20`, `sepThemeStyles` (untitled), `btnCustomStylesEdit` ("Custom styles...") ([`Ribbon.xml:179`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:179) through `:202`). The last row is a **menu child**. It repeats `OnThemeSettingsClick`, which the primary already runs.

**Why the menu looks like "the form button".** Every `styN` row is hidden unless the selection is exactly one Custom Activity/Custom Milestone row **and** at least one user-created style exists (F6). In a workbook with zero custom styles - or with no eligible selection - all 20 rows disappear and the only visible row is `btnCustomStylesEdit`. That is the owner's description. The 20-row bank is already the list; the defect is its empty state.

**Target shape.**

```
mnuThemeSettings
  sty1                    row 1: the clear action, always labelled None
  sty2 .. sty20           projected rows
```

- **Row 1 is always visible and always reads `None`.** Visible whenever the chart arm is live; its label is the existing `None` projection in both states (D2 - the same fallback word the previous drop-down used, not a new phrase); enabled only when `IsCustomStyleMenuAvailable()`. The empty state is therefore carried by enablement and by rows 2-20 being hidden, not by new wording. This guarantees the menu always opens with at least one row, using only `getVisible`/`getLabel`/`getEnabled` on a `button` - the most heavily used projection on this ribbon (B3, B4).
- **Rows 2..20** are visible when `HasUserCustomStyles()` and the row index is below `CustomStyleOptions.Count`; enabled only when `IsCustomStyleMenuAvailable()`.
- The rule reads `CustomStyleOptions`, the user-created list, **not** `GetCustomStyleCount()`, which includes the leading `None` row (F16). The off-by-one is removed rather than adjusted.
- `btnCustomStylesEdit` and `sepThemeStyles` are removed (D3). This is a correction of an R5.27 increment-4 defect: the row duplicated the split primary's command, so it should never have been added. The separator existed only to set that row apart and goes with it.
- Row 1's label is the existing `RibbonDropdownProjection.GetCustomStyleItemLabel` result, which is `None` at index 0 (F16). `GetCustomStyleRowLabel` gains no index-0 branch, so `The_leading_item_is_the_none_clear_item_and_count_includes_it` stays green unchanged.

**Why not a title-bearing separator.** A `menuSeparator` with `title`/`getTitle` is documented (F-M4, F-M5), but a menu whose only child is a separator is not, and the owner's zero-style case is exactly that state. Revision 2 does not build on it. A `labelControl` is not a legal menu child (F-M2, F-M3) and must not be used.

**Row visibility and enablement (D2).** Two callbacks, both public with exact signatures and both with internal state-service overloads:

- `bool GetCustomStyleRowVisible(IRibbonControl)` - index 0: the chart arm; index >= 1: `HasUserCustomStyles() && index < CustomStyleOptions.Count`.
- `bool GetCustomStyleRowEnabled(IRibbonControl)` - `IsCustomStyleMenuAvailable()` for every row.
- `string GetCustomStyleRowLabel(IRibbonControl)` - unchanged: index 0 is `None` through the existing projection (D2), and index >= 1 is the existing projection. No empty-state sentence exists.

**Why not a true runtime list.** A `splitButton` requires exactly one `menu` child, and that menu is `CT_MenuRegular` with statically declared children (F-M1, F-M2). `dynamicMenu` is a sibling control, not a legal substitute for a split's menu; using it would remove the primary's direct dialog action. The 20-row projection is the maximum fidelity available for "primary opens the dialog, arrow shows the list".

**Option (b) from the brief - demote `spbThemeSettings` to a plain button.** Schema-legal, but it **removes the list entirely**, cannot produce the requested menu, and changes the contract downward: splits 13 -> 12, gate-map entries 113 -> 112 (the container entry), and `ThemeSettingsSplit` / `ThemeSettingsMenu` would have to be retired. Recommendation: reject.

**Smallest diff under the recommendation.**

- `Ribbon.xml`: add `getEnabled="GetCustomStyleRowEnabled"` to `sty1..sty20`; delete `sepThemeStyles` and `btnCustomStylesEdit` (D3).
- `GanttRibbon.Callbacks.cs`: add `GetCustomStyleRowEnabled(IRibbonControl)` + its internal overload; leave `GetCustomStyleRowLabel` unchanged (row 1 is `None` through the existing projection); change `GetCustomStyleRowVisible` to the count-based rule above.
- `RibbonStateService.State.cs`: add `HasUserCustomStyles()` and `IsCustomStyleListVisible()` (the chart arm), each a one-line read over the snapshot; no Excel access.
- `RibbonControlIds.cs`: delete `CustomStylesEdit` (compile errors catch stale uses - eleven sites, F23).
- `RibbonState.cs`: remove the `RibbonControlIds.CustomStylesEdit` clause from the Theme settings arm; the container/primary clauses stay. The style rows use `GetCustomStyleRowEnabled`, not the shared truth table.
- `RibbonGlyphCatalog`/generator: remove `btnCustomStylesEdit`; delete the 16 px theme pair (see A3).

**Contract deltas (D3 correction).** Commands **99**; gate map **112**; `onAction` distinct names remain **46** (`OnThemeSettingsClick` still used by the primary); `onChange` 2; splits 13; style rows 20; groups 8; galleries 0. These are the pre-error values restored, not a reduction: the retention contract is re-pinned here, and the id must not be re-added without a new decision.

**Must not change.** The primary `btnThemeSettings` (id, label, `OnThemeSettingsClick`, gate), the 20 `styN` ids and their `OnCustomStyleRowPick` handler, the style-registry projection, and the "no dead choice" execution-time re-check in `OnCustomStyleRowPick`.

**Acceptance tests.**

- Update the menu-children arrays at [`RibbonLayoutContractTests.cs:556`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:556) and [`GanttRibbonXmlTests.cs:164`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:164) to `[sty1..sty20]`, and pin the absence of `btnCustomStylesEdit` from the menu and from `ExpectedCommandIds`.
- Update the two "no `getEnabled`" assertions ([`RibbonLayoutContractTests.cs:566`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:566), [`GanttRibbonXmlTests.cs:176`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:176)) to expect `GetCustomStyleRowEnabled`.
- Update the gate map: delete `btnCustomStylesEdit|GetEnabled` at [`RibbonLayoutContractTests.cs:238`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:238); change the 20 `styN|-` entries at `:239`-`:242` to `styN|GetCustomStyleRowEnabled`. Count 112 after the D3 correction (99 commands).
- Insert the 20 `styN` ids into the ordered gated pin at [`GanttRibbonXmlTests.cs:460`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:460) after `ThemeSettings`; delete the `CustomStylesEdit` entry (B5.3).
- New `Zero_user_styles_shows_one_disabled_none_row`: zero styles -> `GetCustomStyleRowVisible(sty1)` true, `GetCustomStyleRowLabel(sty1)` is `None`, `GetCustomStyleRowEnabled(sty1)` false, `GetCustomStyleRowVisible(sty2)` false. This is the test the review found missing, and it pins D2.
- New `One_user_style_lists_none_and_the_style_and_disables_them_without_an_eligible_row`: `sty1` label `None`, `sty2` label `Alpha`, `sty3` hidden, both visible rows disabled without an eligible selection.
- New `An_eligible_custom_row_enables_the_visible_style_rows`: `sty1`/`sty2` enabled, `sty3` false.
- Positive test for the new enablement callback: `The_row_enablement_callback_refuses_a_row_beyond_the_registry` constructs one style and asks about `sty5`, asserting false.
- The five existing `CustomStyleRibbonTests` facts (N9):
  - `The_style_menu_is_unavailable_when_the_selection_is_not_one_body_row` ([`:121`](../tests/GanttCreator.AddIn.Tests/CustomStyleRibbonTests.cs:121)) keeps `IsCustomStyleMenuAvailable()` false; its row assertion flips from hidden to **visible and disabled**; renamed `..._keeps_the_list_visible_and_disabled`.
  - `The_style_menu_is_available_for_a_single_custom_activity_row_with_custom_styles` ([`:137`](../tests/GanttCreator.AddIn.Tests/CustomStyleRibbonTests.cs:137)) stays available, visible and now also enabled.
  - `The_style_menu_is_available_for_a_single_custom_milestone_row` ([`:150`](../tests/GanttCreator.AddIn.Tests/CustomStyleRibbonTests.cs:150)) same change.
  - `The_style_menu_is_unavailable_when_no_custom_style_exists` ([`:165`](../tests/GanttCreator.AddIn.Tests/CustomStyleRibbonTests.cs:165)) keeps `GetCustomStyleCount() == 1`; now asserts `sty1` visible and labelled `None`, disabled, with `sty2` hidden.
  - `The_style_menu_is_unavailable_for_a_non_style_type_even_with_custom_styles` ([`:181`](../tests/GanttCreator.AddIn.Tests/CustomStyleRibbonTests.cs:181)) keeps availability false and count 2; now asserts `sty1` visible (`None`) and disabled.
- `RibbonCallbackSignatureTests`: no new rule. `getImage`/`getEnabled`/`getVisible`/`getLabel` are already covered for `button` (F22), and no `menuSeparator` attribute is added.
- Live: open the menu with 0, 1 and 20 styles, with and without an eligible row selected; confirm the `None` row, the enablement, and that no dead "Custom styles..." row remains.

**Rejected shapes.** `labelControl` as a menu child (illegal); a titled `menuSeparator` header (unproven for the separator-only case, and the very state the fix is for); a `dynamicMenu` (loses the split primary); demoting the split (loses the list).

### A5 - Make Duplicate chart a large button

**Current state (fact).** `btnDuplicateChart` has no `size` attribute and is the fourth child of `boxSheetStack` (F9). The Sheet group's three direct children are `spbRefresh` (large), `boxSheetStack` (four normal controls), `spbFix` (large).

**Target.** `btnDuplicateChart` becomes a direct child of `grpSheet`, after `spbFix`, with `size="large"`. `boxSheetStack` keeps Warnings, Cells and Chart - three small rows. This satisfies the owner's request and removes the fourth-row overflow risk from the stack (I4, U1). No other control demotes: the stack's remaining three controls fit the conventional height, and the group grows by one large column rather than by a row.

**Layout budget.** The Sheet group goes from `large + small-stack + large` to `large + small-stack + large + large`. A large button is roughly 64-72 px wide at 96 dpi. Custom groups do not resize themselves (F-M5), so at a narrow window the tab overflows rather than the group shrinking. The live gate measures 1366/1920/2560 px (U2). If the owner requires constant width, the only alternatives are to demote Warnings into the Fix menu (different gate, recovery surface - rejected by ADR-0058's spirit) or to leave Duplicate normal (rejects the request). Neither is recommended.

**Smallest diff.**

- `Ribbon.xml`: delete `btnDuplicateChart` from `boxSheetStack`; add it as the last child of `grpSheet` with `size="large"`; keep id, label, glyph callback, gate, keytip, screentip and supertip unchanged.
- `gen-ribbon-glyphs.ps1`: `btnDuplicateChart` size 16 -> 32; Resources: add `duplicate-chart-{light,dark}-32.png`; delete `duplicate-chart-{light,dark}-16.png` (they become orphans otherwise).
- `RibbonGlyphCatalog.g.cs`: regenerated at 32.
- No `RibbonState` change; the id and gate are unchanged.

**Must not change.** `btnDuplicateChart` id, label, gate, keytip, `OnDuplicateChartClick`, the command/gate counts (they do not move), and the three remaining stack rows in their order.

**Acceptance tests.**

- Update `The_sheet_group_puts_the_fix_and_refresh_splits_beside_one_stacked_column` ([`GanttRibbonXmlTests.cs:200`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:200)): four group children in order `spbRefresh`, `boxSheetStack`, `spbFix`, `btnDuplicateChart`; the stack has exactly `btnWarnings`, `btnToggleCellLock`, `btnToggleChartLock`; Duplicate has `size="large"` and no child position.
- Ordered gated pin: move `DuplicateChart` from between `Warnings` and `RepairConfig` to after `ValidateSheet` ([`GanttRibbonXmlTests.cs:525`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:525)) (B5.2).
- The A2 anti-class test covers split primaries; add `Every_large_button_with_a_catalogue_entry_serves_a_32px_glyph`, scoped to `button[@size='large']` whose `getImage` is `GetGlyph` (same helper and positive control), so this cannot regress.
- Glyph gate: no 16 px duplicate asset remains; the 32 px pair exists.
- Live: Sheet group renders four columns without clipping; Duplicate's face is crisp; the tab still fits at 1920 px (and the measured widths are recorded).

### A6 - Page setup form aligned with Microsoft's Page Setup dialog

**Current state (fact).** A 392x280 fixed dialog, absolute positions, left-aligned captions, four fields and a read-only height, a red warning label, OK/Cancel bottom-right, `AutoScaleMode.Dpi` (F10). It is functional but reads as a custom utility dialog, not Excel's Page Setup.

**Target (D4): a single page with grouped sections, modelled on Excel's Page Setup vocabulary and mechanics, with only the fields this product can represent.**

```
Page setup
+--------------------------------------------------------------+
| +- Page size ---------------------------+                     |
| | Page size       [A4 (landscape)   v]  |                     |
| | Custom width    [ 29.70 ] cm          |                     |
| | Measured height   21.00 cm            |                     |
| +---------------------------------------+                     |
| +- Margins -----------------------------+                     |
| | All sides       [Normal           v]  |                     |
| | Custom margin   [  1.50 ] cm          |                     |
| | A custom size ignores page margins.   |                     |
| +---------------------------------------+                     |
|                                                               |
|                              [OK]  [Cancel]                   |
+--------------------------------------------------------------+
```

The Margins group holds the margin preset, the custom centimetres and the "A custom size ignores page margins." hint (visible only in custom size). Both groups are visible at once. The existing `PageSetupSection` still decides which group receives initial focus; `OnLoad` focuses the same field it focuses today.

**Why grouped sections, not tabs.** There are only two settings to change, so a tab strip would add a navigation concept the content does not need and would hide half of it at a time. Group framing also matches Excel's Page Setup dialog more closely at this size than a tab strip would. The section contract (`PageSetupSection.Size` / `Margin`) survives as initial-focus selection instead of tab selection, so the two primaries and two Custom rows keep their meaning without adding anything new. D4 records the choice.

**Control vocabulary and order (Page size group).** Excel's Page tab order is Orientation, Scaling, Paper size, Print quality, First page number. This product has no scaling and no print settings; its preset is atomic (paper + orientation). Therefore:

- **Page size** combo: the four `SizePresets.DisplayName` values plus `Custom`. The label carries the orientation because the stored value is one key; a separate Orientation radio pair would let the user build combinations the schema cannot store.
- **Custom width (cm)**: numeric, enabled only for Custom, 2 decimals, 0.5 cm increment, band-clamped by `CustomSizeCm`.
- **Measured height**: read-only text, `Not measured` or `n.nn cm`; never an input.
- No Orientation, Scaling, Print quality or First page number fields.

**Margins group.** Excel has four independent margins (Top/Bottom/Left/Right), Header/Footer distance and Centre-on-page. This product stores one uniform `GanttPlotMargin` band (`Narrow`/`Normal`/`Wide`/`Custom` + one centimetre value); four inputs would require a schema and renderer change. The form therefore shows one **All sides** combo + custom cm, and the hint. This is the largest deliberate deviation from Excel's layout, and it is a schema limitation, not a UI preference.

**Layout mechanics.**

- One page with two `GroupBox` sections named `pageSizeGroup` and `marginsGroup`; no `TabControl` and no tab pages.
- Each group holds a two-column `TableLayoutPanel`: column 0 `AutoSize` with labels `Anchor = Right` (right-aligned), column 1 `Percent 100` with controls.
- Units are separate labels (`cm`) inside the control column, not baked into the numeric.
- Buttons stay in a bottom `FlowLayoutPanel` (`RightToLeft`): OK then Cancel; `AcceptButton = okButton`, `CancelButton = cancelButton`. Esc cancels; Enter accepts. No Print button: this product does not print the chart, and Excel's Print button launches the print dialog, which is a new command and outside this work item.
- `FormBorderStyle = FixedDialog`, `MaximizeBox = false`, `MinimizeBox = false`, `StartPosition = CenterParent`, `Font = SystemFonts.MessageBoxFont`, `MinimumSize` set to the design size, `AutoScaleMode = Font` with `AutoScaleDimensions` (replacing `Dpi`).
- Warning text: `ForeColor = SystemColors.HotTrack` (or `WindowText`) instead of the hard-coded `Color.FromArgb(192, 0, 0)`, so high-contrast themes keep it visible. Colour is never the sole signal: the message text is prefixed `Error: ` at display time (N2, F21). The five `PageSetupRequest` sentences are not changed.
- No preview (D4): no `PagePreviewPanel`, no preview rectangle and no repaint contract. The header/footer and sheet sections are not represented either: the product has no printed header/footer feature, and native Excel owns printing of the sheet.

**Preserved contract.** Control `Name`s used by the tests (F11); `InitialRequest`; `Section`; `SelectCustomOnOpen`; `HeightText`; `GetValidatedRequest`; `WroteRequest`; the single write on OK; no write on Cancel; `PageSetupRequest.TryValidate`; the writer seam. The OK handler continues to read the same four fields and to close on a refused write after the service reports it.

**Command-level gates that must pass unchanged (N10).** These exercise the seam the refactor preserves and must be named in the commit, so a red run is not mistaken for an expected change:

- [`PageSetupCommandTests.cs:309`](../tests/GanttCreator.AddIn.Tests/PageSetupCommandTests.cs:309) and `:392` - the two primaries route to their sections and write once.
- [`RibbonDropdownContractTests.cs:94`](../tests/GanttCreator.AddIn.Tests/RibbonDropdownContractTests.cs:94) - the two Custom rows open the form on the matching section.
- `StubPageSetupDialogService` in [`GanttRibbonChartTests.cs:658`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:658) - overrides `ShowPageSetupDialog(PageSetupForm)` and reads `dialog.Section` and `dialog.InitialRequest`; both stay.

**Out-of-scope Excel fields and why.**

| Excel field | Why out of scope |
|---|---|
| Orientation (separate radio) | Encoded in the atomic size preset; a separate control could create an unstorable combination. |
| Scaling / Fit to | The chart is sized by the preset, not scaled to a percentage. |
| Print quality, First page number | The add-in does not drive Excel's print pipeline. |
| Header/footer section | Dropped by D4; the product has no printed header/footer feature. |
| Sheet section: print area, print titles, gridlines, headings, comments, errors, page order | Dropped by D4; native Excel owns printing of the sheet, and the add-in's page settings describe the chart composition, not the print job. |
| Centre on page (horizontal/vertical) | The chart is positioned by the scene/layout, not by the print dialog. |
| Four independent margins | The workbook schema stores one uniform margin band. |
| Print button | New command and a new Excel print dependency; not part of this refinement. |

**Acceptance tests.**

- All nine existing `PageSetupFormTests` facts keep passing unchanged (they find by `Name`).
- New `The_dialog_opens_with_the_group_for_its_section_focused`: `Section = Size` focuses the page-size field; `Section = Margin` focuses the margin field; both groups are on the one visible page and no `TabControl` exists.
- New `Ok_reads_fields_from_both_groups`: set the page-size group's size and the margins group's margin, invoke OK, and assert the validated request carries both. This is the positive test for the grouped-page layout.
- New `The_dialog_uses_font_scaling_and_has_a_minimum_size`: `AutoScaleMode == Font`, `MinimumSize != Size.Empty`, `AcceptButton`/`CancelButton` are the two buttons.
- New `The_warning_states_the_word_error_before_the_reason`: drive a refusal and assert the visible label starts with `Error: ` (N2).
- Custom size still disables the margin combo and numeric and shows the hint; custom margin still enables the numeric; measured height is still read-only.
- The three command-level gates above pass with no edit.
- Live/manual: 100/150/200 % DPI, light/dark/high-contrast, keyboard-only traversal, Esc and Enter.
- No Excel COM path is added; the form remains modal on the STA thread via the existing seam.

### A7 - Icon ink: scoped two-tone on the 32 px assets, gate enforcement

#### A7.1 Colour precedence, palette roles and scope

The owner's precedence is applied literally: industry standard where one genuinely exists, then Kroll general colouring within the approved pairings, and never the product's critical/planned/as-built activity colours. The hex values below are **derived from the supplied RGB values** (`#14487F` from 20,72,127; `#4C9FC8` from 76,159,200; `#43B049` from 67,176,73; `#C4D600` from 196,214,0; `#E2665C` from 226,102,92). RGB is authoritative; the OCR-corrupted hex strings in the brand pages were not used.

**Scope (revision 2).** Two-tone ink applies to the **28 `slug|32` pairs only** - the faces of large controls, where 32 px gives an accent room to read. Every **`slug|16`** pair keeps the existing neutral single stroke and is not regenerated by the recolour commit. The six column tick/dash assets and both padlock pairs are 16 px only, so they are outside the scope by construction rather than by exception.

**Source status of every non-Kroll claim.** This replaces revision 1's unsourced "industry:" labels (N3).

| Claim | Status | Source |
|---|---|---|
| Refresh = green | Owner ruling, recorded | Owner instruction 2026-12-08, carried by the brief |
| Check / validate = green | Convention, no primary source cited here | none; the check shape carries the meaning and `validate` is 16 px, outside the scope |
| Destructive = red | Convention, no primary source cited here | none; recorded as a convention in the manifest `reason` |
| Critical = red | Convention, no primary source cited here | none; recorded as a convention in the manifest `reason` |
| Export/download = green | Convention, no primary source cited here | none |
| PowerPoint = brand red-orange | **Not established** | `#E2665C` is Kroll Punch, a Kroll secondary used as an approximation, not a Microsoft brand hex. Approved as a written exception by D5 (2026-12-08) |
| Warning = amber | Not claimed | `warnings` is 16 px and stays neutral; no amber is used and no rule is contradicted (N5) |
| Locked = red, unlocked = green | Not claimed | the padlock states are 16 px single-colour; the closed/open shackle carries the state |

**Palette roles.** Three pairs only. Fewer pairs than revision 1, chosen so each has one meaning:

| Role | Light theme | Dark theme | Use |
|---|---|---|---|
| `kroll-blue` | `#14487F` | `#14487F` (accent) | primary on light, accent on dark |
| `sky-blue` | `#4C9FC8` | `#4C9FC8` (primary) | accent on light, primary on dark |
| `kroll-green` | `#43B049` | `#43B049` (accent) | success on light |
| `lime-green` | `#C4D600` | `#C4D600` (primary) | accent on light, success primary on dark |
| `punch` | `#E2665C` | `#E2665C` | the four documented red exceptions |

| Pair | Light primary / accent | Dark primary / accent | Approved |
|---|---|---|---|
| `kroll-blue-sky-blue` | `kroll-blue` / `sky-blue` | `sky-blue` / `kroll-blue` | yes |
| `kroll-green-lime` | `kroll-green` / `lime-green` | `lime-green` / `kroll-green` | yes |
| `semantic-red` | `punch` / `kroll-blue` | `punch` / `sky-blue` | yes, as a written D5 exception - `exception: true` with a written reason |

**Role swap, not tints.** On a dark ribbon the lighter member of the pair becomes the primary stroke; no off-brand tint is invented. Tertiary colours are not used at all, which removes the brand-internal conflict revision 1 carried into D5.

#### A7.2 Asset audit: 57 pairs, keyed by what the gate checks

The audit is keyed on `slug|size` because that is the unit the gate verifies. Every picture-bearing command is covered because the catalogue is a function from control id to `slug|size`, pinned by `The_ribbon_and_the_catalogue_agree_on_every_control` ([`RibbonGlyphAssetsTests.cs:138`](../tests/GanttCreator.AddIn.Tests/RibbonGlyphAssetsTests.cs:138)); the 43 picture-free commands are listed in A7.3.

**Table A - the 28 two-tone `slug|32` pairs.**

| # | Slug | Pair | Light P / A | Dark P / A | Basis | Exception |
|---|---|---|---|---|---|---|
| 1 | `initialise-sheet` | blue-sky | blue / sky | sky / blue | Kroll | - |
| 2 | `paste` | blue-sky | blue / sky | sky / blue | Kroll | - |
| 3 | `undo` | blue-sky | blue / sky | sky / blue | Kroll | - |
| 4 | `show-columns` | blue-sky | blue / sky | sky / blue | Kroll | - |
| 5 | `scan` | blue-sky | blue / sky | sky / blue | Kroll | - |
| 6 | `scaling` | blue-sky | blue / sky | sky / blue | Kroll | - |
| 7 | `duration-mode` | blue-sky | blue / sky | sky / blue | Kroll | - |
| 8 | `copy-editable` | blue-sky | blue / sky | sky / blue | Kroll | - |
| 9 | `theme-settings` | blue-sky | blue / sky | sky / blue | Kroll | - |
| 10 | `duplicate-chart` | blue-sky | blue / sky | sky / blue | Kroll | - |
| 11 | `add-activity` | blue-sky | blue / sky | sky / blue | Kroll | - |
| 12 | `add-milestone` | blue-sky | blue / sky | sky / blue | Kroll | - |
| 13 | `delineator` | blue-sky | blue / sky | sky / blue | Kroll | - |
| 14 | `spacer` | blue-sky | blue / sky | sky / blue | Kroll | - |
| 15 | `splitter` | blue-sky | blue / sky | sky / blue | Kroll | - |
| 16 | `procurement` | blue-sky | blue / sky | sky / blue | Kroll | - |
| 17 | `span-delay` | blue-sky | blue / sky | sky / blue | Kroll | - |
| 18 | `circle-dashed` | blue-sky | blue / sky | sky / blue | Kroll | - |
| 19 | `page-portrait` | blue-sky | blue / sky | sky / blue | Kroll | - |
| 20 | `page-landscape` | blue-sky | blue / sky | sky / blue | Kroll | - |
| 21 | `slide-16x9` | blue-sky | blue / sky | sky / blue | Kroll | - |
| 22 | `slide-4x3` | blue-sky | blue / sky | sky / blue | Kroll | - |
| 23 | `refresh-chart` | green-lime | green / lime | lime / green | owner ruling: Refresh = green | - |
| 24 | `export-png` | green-lime | green / lime | lime / green | export convention | - |
| 25 | `remove` | semantic-red | punch / blue | punch / sky | destructive convention | yes |
| 26 | `critical-span` | semantic-red | punch / blue | punch / sky | critical convention | yes |
| 27 | `critical-milestone` | semantic-red | punch / blue | punch / sky | critical convention | yes |
| 28 | `send-to-powerpoint` | semantic-red | punch / blue | punch / sky | Kroll approximation, D5 approved | yes |

**Table B - the 29 single-colour `slug|16` pairs. All keep the existing stroke (`#1F1F1F` light, `#F2F2F2` dark) and are byte-identical after A7.**

| Group | Slugs | Why single |
|---|---|---|
| Column state (2) | `column-visible`, `column-hidden` | tick vs dash carries the state; colour would add nothing and the owner did not ask for it |
| Padlock state (4) | `cell-lock-closed`, `cell-lock-open`, `chart-lock-closed`, `chart-lock-open` | the closed/open shackle carries the state; red/green at 16 px is the least legible size in the set |
| Control glyphs (23) | `repair`, `validate`, `add-activity`, `circle-dashed`, `span-delay`, `critical-span`, `procurement`, `add-milestone`, `critical-milestone`, `delineator`, `spacer`, `splitter`, `promote`, `demote`, `move-up`, `move-down`, `expand-all`, `collapse-all`, `chart-title`, `calendar`, `warnings`, `diagnostics`, `open-log` | menu rows and small buttons; two-tone loses its accent at 16 px, and the shape carries the meaning |

Count check: 2 + 4 + 23 = 29. Table A is 28. Total 57 pairs, 114 PNGs (F25).

> **Revision 3 correction (2026-12-09, increment 7 as shipped).** The audit above
> mis-states `repair`: the shipped `btnRepairConfig` is in the large Fix split and
> serves `repair|32`, not 16 px. Table A names exactly 28 pairs and omits `repair`,
> so the implementation recolours the 28 named pairs and keeps `repair|32` single
> with `excluded: true` and a written reason in the manifest. The single-colour
> total is unchanged at 29 pairs: 28 at 16 px plus `repair|32`. The gate's segment
> test is evaluated in premultiplied space (`12 * alpha + 1`) because WPF stores
> Pbgra32; the plan's ±12 applies to visible ink and the extra unit is integer
> storage rounding. Evidence: R5.28 increment 7.

No icon may use a chart entity token. The activity tokens are `#00B0F0`, `#92D050`, `#00B050`, `#FF0000` ([`GanttCatalogues.cs:309`](../src/GanttCreator.Core/GanttCatalogues.cs:309)); none of the icon roles above reuses them.

#### A7.3 Commands with no picture, and why

These 43 command ids deliberately stay picture-free: `btnPasteWithPreview`; `edtPlotStartDate`, `edtPlotFinishDate`; `chkPlotStartAuto`, `chkPlotFinishAuto`; `ddnPlotTimeScale`, `ddnDescriptionLabel`, `ddnDateLabel`; `A4Portrait`, `A4Landscape`, `Presentation16x9`, `Presentation4x3`, `SizeCustom`; `Narrow`, `Normal`, `Wide`, `Custom`; `sty1`-`sty20`; `btnToggleAutoRefresh`; `btnDurationCalendar`, `btnDurationWorking`; `btnWorkDaySettings`; `btnExportPngTargetClipboard`, `btnExportPngTargetFile`. Their state is carried by the label, the tick, the drop-down value or the checked/pressed state; adding a picture would crowd menus or duplicate a sibling.

#### A7.4 How the generator expresses ink (no hand-painted assets)

```mermaid
flowchart LR
    A[geometry tables] --> B[gen-ribbon-glyphs.ps1]
    C[ink and pair tables] --> B
    B --> D[committed PNGs]
    B --> E[scripts ribbon-glyph-manifest.json]
    D --> F[check-ribbon-glyphs.ps1]
    E --> F
    G[Ribbon.xml] --> F
    H[RibbonGlyphCatalog.g.cs] --> F
    F --> I[verify-quick.ps1 fast path]
    B --> J[-Verify temp render]
    J --> K[byte-identical proof in verify.ps1]
```

- Keep `$glyphs` as geometry only. Add an `$ink` table keyed by `slug|size`:

  ```powershell
  'remove|32' = @{
      Pair     = 'semantic-red'
      Accent   = @(4, 5)          # 1-based indexes into the geometry array
      Exception = $true
      Reason    = 'Destructive action: red is a convention; pair is a written exception to the closed Kroll set.'
  }
  'column-visible|16' = @{
      Pair     = 'neutral'
      Accent   = @()
      Exception = $false
      Reason    = 'Single-colour state glyph; unchanged by the recolour.'
  }
  ```

- `$pairs` holds the three pair definitions from A7.1 with `Approved` and, for `semantic-red`, a mandatory `Reason`.
- `$palettes` becomes role -> RGB, light and dark sections. The generator resolves a glyph's pair and draws each geometry item with the primary or accent pen according to `Accent`; `Accent = @()` draws every item with the primary pen only, exactly as today.
- The generator emits `scripts/ribbon-glyph-manifest.json` from the same tables that draw the PNGs, so it cannot drift by hand. Schema: `version`, `channelTolerance`, `assets[]` with `slug`, `size`, `palette`, `ink` (`Single`|`TwoTone`), `pair`, `primaryRole`, `accentRole`, `primaryHex`, `accentHex`, `exception`, `reason`, `sha256`.
- **Location (N7):** `scripts/ribbon-glyph-manifest.json`. It is not embedded in the add-in payload. The manifest contract is PowerShell-only; `RibbonGlyphAssetsTests` keeps the in-process existence check and does not read the file, so no test depends on repository-relative path resolution.
- **Determinism, proven (N6):** `gen-ribbon-glyphs.ps1 -Verify` renders every pair into a temp folder and compares SHA-256 against the committed PNG and the manifest entry, then prints `verify: 114/114 byte-identical`. The normal generation path is unchanged. `verify-quick.ps1` keeps the fast check (`:112`); `scripts/verify.ps1` passes `-Verify`. The observed output is recorded in the work item. The manifest hash alone is explicitly **not** offered as the determinism proof, because a joint regeneration would move both sides together.

#### A7.5 Gate changes

`check-ribbon-glyphs.ps1` currently computes one alpha-weighted mean per image and compares it to one stroke (F12). That cannot validate two-tone ink, and its referenced set cannot see generator state pairs (F17). Replace both:

1. Read `scripts/ribbon-glyph-manifest.json`; require exactly one entry per committed slug/size/palette and exactly one committed PNG per entry.
2. The referenced set **is** the manifest. Orphans are committed PNGs with no entry; missing assets are entries with no PNG. For catalogue controls, assert the manifest set equals the XML/catalogue-derived set (one-time equality check recorded in the A7 commit; the permanent invariant thereafter).
3. Pair legality: every `TwoTone` pair is `kroll-blue-sky-blue` or `kroll-green-lime`, or carries `exception: true` with a non-empty `reason`. Assert the exception set is exactly `remove|32`, `critical-span|32`, `critical-milestone|32`, `send-to-powerpoint|32` - no more, no fewer (N4).
4. Ink classification, exactly as §R2.2 B2: size exact; ink present; every non-transparent pixel on the primary-to-accent RGB segment within 12; `TwoTone` requires both endpoints present; `Single` requires nothing further.
5. Declared set: every `slug|32` entry is `TwoTone`, every `slug|16` entry is `Single`; `column-visible`, `column-hidden`, `cell-lock-closed`, `cell-lock-open`, `chart-lock-closed`, `chart-lock-open` appear only at 16 px and only as `Single`.
6. SHA-256 per file matches the manifest.
7. Keep the existing checks: no `imageMso`; XML `getImage` ids <-> catalogue keys; both palettes; `GetSizeImage` in `$dynamicCallbacks`.
8. Self-tests: good single; good two-tone; a two-tone image with an exact 50 % overlap pixel (must pass); a two-tone image missing its accent (must fail); a third colour off the segment (must fail); a 16 px asset declared `TwoTone` (must fail); an unapproved pair without a reason (must fail); a 32 px asset on disk with no manifest entry (must fail); a bad hash (must fail); a wrong size (must fail). A broken checker must fail its own positive tests.

`check-ribbon-icons.ps1` is unchanged: it already reports "no imageMso ids remain" and stays as the guard against reintroduction.

**Acceptance tests for the ink work.**

- `check-ribbon-glyphs.ps1` self-tests pass, then verify all 114 assets, as above.
- `gen-ribbon-glyphs.ps1 -Verify` prints `114/114 byte-identical`; the line is recorded.
- The C# anti-class tests from A2/A5 keep the size half honest; ink is PowerShell-gated.
- `RibbonGlyphAssetsTests` remains the in-process asset-existence check and is unchanged; the manifest contract is stated as script-only.
- The A7 commit shows zero `-16.png` paths in `git diff --stat`, proving the 58 untouched assets.
- Human review of every regenerated 32 px icon on light and dark ribbons, and of the four red exceptions, is the visual gate. No screenshot is accepted as proof of an API rule.

---

## B. Decisions and owner rulings

Revision 2 kept D1-D7 and **dropped D8**, which asked the owner to codify "a split container carries the same gate as its primary". That rule already exists (F8, [`02-ARCHITECTURE.md:317`](../docs/02-ARCHITECTURE.md:317)) and is applied in A1 without a ruling. All seven remaining decisions were ruled by the owner on 2026-12-08; the rulings are recorded in full under [Owner rulings (2026-12-08)](#owner-rulings-2026-12-08), and this table records the ruling and its consequence rather than open options.

| # | Decision | Ruling (2026-12-08) | Implementation consequence |
|---|---|---|---|
| D1 | Margin split disable scope | The whole margin split - primary and arrow - is disabled when the size is Custom. A menu the user cannot act on is dead weight. The Size split is the escape from custom size. | A1 as written: both `spbMargin` and `btnMarginSetup` carry `GetMarginEnabled`; the `MarginSetup` state arm is deleted. |
| D2 | Theme menu empty state | Row 1 shows `None` at zero custom styles - the same fallback word the previous drop-down used, not a new phrase. | The `No custom styles yet` sentence is dropped. Row 1 is always visible and always reads `None`; `GetCustomStyleRowLabel` gains no index-0 branch. |
| D3 | `btnCustomStylesEdit` | Remove it. Not a retention exception and not a feature removal: the split primary already carries the command, and the row was added in error in the previous run, duplicating it. | Treated as a correction to an R5.27 increment-4 defect. The retention contract returns to its pre-error value for that id (99 commands, 112 gate-map entries) and is re-pinned; A4 is unconditional. |
| D4 | Page setup form shape | A single page with grouped sections, not tabs, because there are only two settings. Align vocabulary, label alignment, group framing and OK/Cancel/Esc with Excel; drop tabs, header/footer, sheet sections and preview. | A6 as written for one page: two `GroupBox` sections, the section contract drives initial focus, and no preview control or file. |
| D5 | Icon colour authority and the red exception | Approved as the plan states: industry standard where one genuinely exists (Refresh green, destructive red), otherwise Kroll Blue / Kroll Green inside the closed pair set, Punch red only for the four named destructive/blocked icons, no tertiary colours, never the activity colours. | A7 as written; the `semantic-red` exception set stays exactly four 32 px pairs. |
| D6 | Page presets | Keep the four existing presets exactly as they are, each with its own custom icon. Do not add Letter, Legal or A5. | A2 as written: four preset glyphs plus `scaling` for `Custom`; no new preset key, row or schema value. |
| D7 | Theme icon geometry | Serve the theme glyph at the correct size first; redesign the artwork only if a live Excel review still reads poorly. | A3 as written: catalogue and generator move to 32 px; geometry change deferred until the live review rejects it. |

---

## C. Cost and risk

Baseline `verify-quick`: 628.1 s (per the brief). No new project, package or Office permission is added.

| Item | Files touched | New assets | Test deltas | Gate-map / count delta | Expected `verify-quick` impact | Live-Excel-only risks |
|---|---|---|---|---|---|---|
| A1 margin gate | `Ribbon.xml`; `RibbonState.cs`; `RibbonLayoutContractTests`; `GanttRibbonChartTests`; `RibbonStateGateTests`; `RibbonStateSnapshotTests` | 0 | 1 replaced, 2 extended, 2 assertions deleted, 1 new predicate test | 2 gate values change; count 113 | +2-4 s | Whether Excel disables the arrow with the container; whether users can still leave custom size via Size |
| A2 size glyph | `Ribbon.xml`; `GanttRibbon.Callbacks.cs`; `gen-ribbon-glyphs.ps1`; `check-ribbon-glyphs.ps1`; `RibbonGlyphCatalog.g.cs`; 2 test files | 8 PNGs (4 slugs x 2) | 1 new callback test, 1 anti-class test, 1 asset assertion updated, 1 XML assertion updated | 0 | +3-6 s | Whether the split face repaints on preset change; whether Excel requests the 32 px pair |
| A3 theme size | `gen-ribbon-glyphs.ps1`; `RibbonGlyphCatalog.g.cs`; Resources | 2 PNGs (32 px pair) | Existing asset test + A2 anti-class test | 0 | +1-2 s | Visual acceptability at 32 px native; DPI rendering |
| A4 theme menu | `Ribbon.xml`; `GanttRibbon.Callbacks.cs`; `RibbonStateService.State.cs`; `RibbonControlIds.cs`; `RibbonLayoutContractTests`; `GanttRibbonXmlTests`; `GanttRibbonXmlTests.Callbacks`; `RibbonStateSnapshotTests`; `CustomStyleRibbonTests`; generator/catalogue | 0 (delete the 16 px theme pair, D3) | 3 new tests, 1 new positive test, 5 facts updated, and every pin edit listed in B5 | commands 99, gates 112 (the pre-error values, restored by the D3 correction); splits 13; `onAction` 46 | +4-8 s | U5 (which state the owner saw); U6 (row `getEnabled` requery while the menu is open) |
| A5 Duplicate large | `Ribbon.xml`; `gen-ribbon-glyphs.ps1`; `RibbonGlyphCatalog.g.cs`; Resources; `GanttRibbonXmlTests` | 2 PNGs (32 px), delete 2 x 16 px | 1 group-shape test updated, 1 ordered pin updated, 1 large-button anti-class test | 0 (commands 100, gates 113, splits 13) | +2-4 s | U2 Sheet group width/overflow at 1366/1920/2560; four-column render |
| A6 form | `PageSetupForm.cs`; `PageSetupFormTests.cs` | 0 | 4 new tests; 9 existing unchanged; 3 command-level gates unchanged | 0 | +3-6 s | WinForms DPI scaling, high contrast, keyboard traversal; no COM; no preview, no tabs (D4) |
| A7 ink | `gen-ribbon-glyphs.ps1`; `check-ribbon-glyphs.ps1`; new `scripts/ribbon-glyph-manifest.json`; 56 regenerated 32 px PNGs; `verify.ps1` | 0 net new | Gate self-tests extended; `-Verify` wired | 0 | +5-10 s | Legibility of the three pairs on light/dark/high-contrast; the four red exceptions; the owner's eye |

**Total asset ledger (recomputed).** Pre-plan: 53 pairs / 106 PNGs (F13), of which 22 pairs are 32 px and 31 are 16 px. After the plan: **57 pairs / 114 PNGs** - 28 pairs at 32 px (56 files) and 29 at 16 px (58 files). Deltas: A2 +8, A3 +2, A5 +2 and -2, A4 -2 (D3). That is **12 new PNGs**, **4 deletions**, **56 recoloured**, **58 untouched** (F25). Revision 1's "12 new, 2 deletions, 8 net new" was wrong because it assumed the theme 16 px pair survived; with D3 removing the duplicate row the net is 8 new files, 12 - 4.

**Warnings that interact.**

- **A3 and A4 interact through the 16 px theme pair.** D3 removes `btnCustomStylesEdit`, so the 16 px theme assets become orphans when A4 lands. A3 must ship first; A4 then deletes the 16 px pair in its own commit.
- **The 20 `styN` rows are the whole theme-menu fix.** D2 ruled that row 1 always reads `None`; the fix must be explained in the commit and the live gate must be run with a real workbook that has zero styles and one style, recording which state the owner saw (U5).
- **A4 changes two gated lists at once.** The 20 rows join the ordered gated pin, and the removed id leaves the command list, the gate map, the exactly-once pin and the snapshot pin. The full site list is F23; a missed site is a compile error or a red test, not a silent pass.
- **A5 changes the Sheet group's width, not its height.** The current four-row stack is already a layout unknown (U1). Moving Duplicate out removes that unknown but adds a large column (U2). Measure both before and after; do not claim a fit without the live observation.
- **A7 touches 56 assets and nothing else.** Treat the bulk regeneration as a dedicated commit with a human visual review, a manifest diff and the `-Verify` output. Do not mix A7 with any behavioural change. The 58 untouched 16 px files are the proof that the scope held.
- **Retention contract.** A4 removes `btnCustomStylesEdit` as a D3 correction of an R5.27 increment-4 defect, so the command and gate counts return to their pre-error values (99 commands, 112 gate-map entries) rather than being reduced; the retention baseline for that id is re-pinned accordingly. Every other item leaves the command count unchanged, and the split, `onAction` and `onChange` counts are unchanged throughout.
- **No analyzer suppression, no `Thread.Sleep`, no `Task.Run` around COM, no test deletion.** The two replaced tests (margin custom-mode, theme menu shape) are replaced by equal-or-stronger facts, not deleted; the deleted assertions belong to deleted state arms and a deleted command id.

---

## D. Increment ordering

### D.0 Step 0 - commit the R5.27 baseline

Before increment 1, and before any file in this plan is touched:

1. `git status --short` must show only the R5.27 paths plus this plan and its review. Commit R5.27 as its own coherent commit or commits, with the R5.27 work-item message. The baseline commit is `218dfde1`.
2. Commit this plan and its review as their own `docs:` commit, because `scripts/verify.ps1` rejects **any** output from `git status --short`, untracked files included, with no allowlist or switch.
3. `pwsh -NoProfile -File scripts/verify.ps1` on the clean tree; observe PASS.
4. Record the commit id in `docs/STATUS.md` and in this section.
5. `git status --short` must then return nothing at all. If it does not, stop - do not start increment 1.

This is a stop condition, not an optional pre-flight. Revision 1 omitted it (B1). Step 2 is not a relaxation of the gate: `plans/*.md` is tracked in this repository, so committing the plan is the intended resolution. Do not edit `scripts/verify.ps1` to relax the check and do not move or stash files out of the tree.

### D.1 The seven increments

One concern per commit; the cheapest and least risky first. Items 1, 2 and 3 never needed a decision. Items 4, 5, 6 and 7 were gated on D1, D2/D3, D4 and D5 respectively; all seven decisions were ruled on 2026-12-08, so every increment is now unblocked.

| Order | Commit theme | Item | Why here | Decision gate |
|---|---|---|---|---|
| 1 | `fix: serve the theme settings glyph at 32px` | A3 | Two assets and one table entry; removes a provable defect; no XML/count change | Yes |
| 2 | `feat: make Duplicate chart a large control` | A5 | Small XML move + two assets; removes the four-row stack risk; moves the ordered pin | Yes |
| 3 | `feat: drive the size split glyph from the preset` | A2 | Eight assets, one callback; independent of decisions; the anti-class test and the checker additions land here | Yes |
| 4 | `fix: disable the whole margin split in custom size` | A1 | Two XML attributes and one dead state arm | D1 (ruled) |
| 5 | `feat: make the theme menu the custom-style list` | A4 | D2 keeps row 1 on `None`; D3 removes the duplicate row as a correction; deletes the 16 px theme pair | D2, D3 (ruled) |
| 6 | `refactor: shape the page setup form on Excel's dialog` | A6 | Isolated WinForms; a single grouped page, no tabs and no preview (D4); no ribbon counts | D4 (ruled) |
| 7 | `feat: two-tone ribbon icons on the 32px assets` | A7 | Largest and purely visual; D5 approved as stated; regenerates 56 assets, adds the manifest, rewrites the gate; must be last and alone | D5 (ruled) |

Each commit runs its targeted tests, then `pwsh -NoProfile -File scripts/verify-quick.ps1`; the branch-final `verify.ps1` runs after the last commit and includes the `-Verify` render. The live gate (`pwsh -NoProfile -File scripts/verify-office.ps1`) is required for A1, A2, A4, A5, A6 and A7, and the observed Excel build and window widths are recorded.

**Recommended decision-free first release:** increments 1-3. They fix the theme size, make Duplicate large, and make the size glyph truthful without touching the retention contract.

**Which findings change ship-readiness.** B1 adds a prerequisite before every increment. B3 and B4 fixed *how* A4 works: the menu no longer depends on unproven Excel behaviour to open, so the only D2 question was wording, and D2 has now ruled it. All seven decisions are ruled (2026-12-08), so the increment sequence is unblocked; what remains is implementation and the live Excel gates named above.

---

## E. Exclusions

- No new command, dialog field, setting key, schema version, dependency, Office permission, signing asset or localisation.
- No change to `Core`, `Office`, the scene model, renderers, worksheet schema, column contract or export fidelity. The only `Core` file read by this plan is `SizePreset.cs`; no `Core` edit is proposed.
- No use of `docs/07-GANTT-ENTITY-GUIDE.md`: ribbon icon colour is not an entity geometry, style-token, label or export rule. The product's activity colours are explicitly not reused.
- No change to the retained command surface. D3 removes `btnCustomStylesEdit` as a correction of an R5.27 increment-4 defect, which restores the pre-error value for that id rather than reducing a contract; no rename of any id, callback, keytip, screentip or supertip.
- No new split, gallery, `dynamicMenu`, `comboBox` or `checkBox`-as-menu-row, and no `menuSeparator` title attributes.
- No removal of `imageMso` (there are none) and no reintroduction of `imageMso`.
- No third glyph theme variant: light and dark only. High contrast continues to resolve to the existing palette rule; no new high-contrast asset set.
- No recolour of any 16 px asset: the six column tick/dash rows, both padlock pairs, Validate and Warnings are explicitly out of scope.
- No `Thread.Sleep`, `Task.Run` around COM, analyzer suppression, catch-and-ignore, test deletion or threshold loosening.
- No change to the date rows, duration split, Copy/Send split, PNG target toggles, Diagnostics group or the `spbRefresh`/`spbFix` container-gate gap recorded as deferred in R5.27.
- No Letter/Legal/A3/A5 presets: D6 ruled that they are not added.
- No changes to the existing R5.27 plan/review files; this plan is a new record, not a rewrite of them.

---

## F. Implementation file map (for the later code mode)

| Area | Files expected to change |
|---|---|
| Ribbon markup | `src/GanttCreator.AddIn/RibbonResources/Ribbon.xml` |
| Ids / constants | `src/GanttCreator.AddIn/RibbonControlIds.cs` (A4 only) |
| State predicates | `src/GanttCreator.AddIn/RibbonState.cs` (delete the `MarginSetup` arm; remove the `CustomStylesEdit` clause), `src/GanttCreator.AddIn/RibbonStateService.State.cs` (`HasUserCustomStyles`, `IsCustomStyleListVisible`) |
| Callbacks | `src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs` (`GetSizeImage` + overloads, `SizeGlyphSlug`, `GetCustomStyleRowEnabled` + overload, `GetCustomStyleRowVisible` rule; row 1 keeps the existing `None` label, so no label branch is added under D2) |
| Glyphs | `scripts/gen-ribbon-glyphs.ps1`, `src/GanttCreator.AddIn/RibbonGlyphCatalog.g.cs`, `src/GanttCreator.AddIn/Resources/*.png`, new `scripts/ribbon-glyph-manifest.json` |
| Glyph gates | `scripts/check-ribbon-glyphs.ps1`; `scripts/verify.ps1` (pass `-Verify`); `scripts/check-ribbon-icons.ps1` unchanged |
| Form | `src/GanttCreator.AddIn/PageSetupForm.cs` only; no preview control and no `PagePreviewPanel.cs` (D4) |
| Tests | `RibbonLayoutContractTests.cs`, `GanttRibbonXmlTests.cs`, `GanttRibbonXmlTests.Callbacks.cs`, `RibbonGlyphAssetsTests.cs`, `RibbonCallbackSignatureTests.cs`, `RibbonStateGateTests.cs`, `RibbonStateSnapshotTests.cs`, `GanttRibbonChartTests.cs`, `CustomStyleRibbonTests.cs`, `PageSetupFormTests.cs`, `PageSetupCommandTests.cs` (must pass unchanged), `RibbonDropdownContractTests.cs` (must pass unchanged) |
| Docs after implementation | `docs/STATUS.md`, `docs/02-ARCHITECTURE.md`, `docs/REPO-MAP.md`, `docs/03-ROADMAP.md`, a new `docs/work-items/R5.28-*.md` |

New work item id: **R5.28** (R5.27 is committed first, per §D.0; do not edit its record except to point to the successor). The work item must be created and the roadmap row added in the first implementation commit, not silently.

---

## G. Summary of headline recommendations

1. **Step 0:** commit R5.27 and prove a clean `verify.ps1` before any increment; record the commit id.
2. **A1:** disable the entire margin split in custom size via `GetMarginEnabled`; delete the now-dead `MarginSetup` state arm; D1 ruled that the whole split goes, that the Size split is the escape path, and that a menu the user cannot act on is dead weight.
3. **A2:** keep `getImage` on `btnSizeSetup` (the only legal slot) and add `GetSizeImage` with an internal resolver seam; four new orientation glyphs at 32 px; the checker gains the five 32 px references and an orphan self-test.
4. **A3:** the theme glyph is a 16 px asset in a 32 px slot; move the catalogue/generator entry to 32 px, add the 32 px pair, and re-review the geometry only if it still reads poorly.
5. **A4:** the menu already is the style bank. Row 1 is always visible and always reads `None` (D2, the same fallback word the previous drop-down used), rows 2-20 follow `CustomStyleOptions`, `getEnabled` distinguishes "visible" from "assignable", and the duplicate dialog row is removed as a correction of an R5.27 increment-4 defect (D3), restoring the pre-error counts. No titled separator, so no unproven menu shape.
6. **A5:** move `btnDuplicateChart` out of the four-row stack, make it a large direct group child, and serve `duplicate-chart` at 32 px; the stack returns to three rows.
7. **A6:** a single page with two grouped sections (`Page size`, `Margins`) rather than tabs (D4), right-aligned label grids, group framing, system-colour warnings with an `Error: ` prefix, font-based DPI scaling, OK/Cancel with Esc (no Print, no preview, no header/footer or sheet sections); one uniform margin field because the schema stores one band.
8. **A7 (D5 approved as written):** two-tone ink on the 28 32 px pairs only, from three semantic pairs; four documented Punch exceptions; every 16 px asset untouched and byte-identical; the generator emits `scripts/ribbon-glyph-manifest.json`; the gate classifies each pixel on the declared-primary-to-accent segment, enforces the declared set, the exception set and the hashes; `-Verify` proves byte-stable regeneration.

---

## Revision 4 — owner colour and indicator feedback

> **Superseded in part by Revision 5.** R4.1 and R4.2's palette and composition are replaced by the neutral-first model in R5; R4.3 and R4.4.3 stand. R5.10 is the itemised register. The text below is kept unedited as history.

**Status:** plan only, 2026-12-09. This revision changes the *colour* model of A7 and the *element type* of the A4 style rows. Revisions 1-3 above stay as history; where this section and an earlier one disagree about unshipped work, this section wins. The R5.28 increment 7 assets (`9e8b5df`) are the baseline this revision changes, not a proposal.

**Inputs read:** this plan (A7.1, A7.2, the owner rulings of 2026-12-08, the Revision 3 note on `repair|32`), [`RIBBON-ICON-AND-FORM-REFINEMENT-FINAL-REVIEW.md`](RIBBON-ICON-AND-FORM-REFINEMENT-FINAL-REVIEW.md), [`ribbon-glyph-manifest.json`](../scripts/ribbon-glyph-manifest.json:1), [`gen-ribbon-glyphs.ps1`](../scripts/gen-ribbon-glyphs.ps1:92), [`check-ribbon-glyphs.ps1`](../scripts/check-ribbon-glyphs.ps1:78), [`Ribbon.xml`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:179), [`GanttRibbon.Callbacks.cs`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1426), [`RibbonDropdownProjection.cs`](../src/GanttCreator.AddIn/RibbonDropdownProjection.cs:171), [`RibbonState.cs`](../src/GanttCreator.AddIn/RibbonState.cs:440).

**Not reopened (owner-approved):** the sizing split (`spbSize` / `btnSizeSetup`), the theme settings button (`spbThemeSettings` / `btnThemeSettings`) and the A2/A3/A5/A6 geometry work. "The sizing split button works well as does the theme setting" is treated as a freeze on those controls; only the theme icon's *ink* changes, because every 32 px face is recoloured.

**Work item:** a new **R5.29** (revision of the shipped R5.28 colour increment). R5.28 keeps its record and gains a successor pointer.

### R4.0 The feedback, translated into three problems

| # | Owner's words | Measurable statement | Artefact that is wrong today |
|---|---|---|---|
| P1 | "the secondary colours are too similar to the background ... use a green or grey/white as the secondary" | The accent is a lightness variant of the primary's hue (Kroll Blue 210.8 deg, Sky Blue 199.8 deg: 11.0 deg apart), so it reads as a smudge; on dark, the blue accent is 1.36:1 against the ribbon | A7.1's `kroll-blue-sky-blue` pair, 22 of 28 two-tone assets |
| P2 | "you have also missed a couple icons, e.g. repair" | The audit keyed on table A/B instead of on the manifest, so `repair\|32` fell between the two tables; 28 product glyphs at 16 px are also still mono | A7.2 tables A/B, the `excluded` field, the empty `repair` reason |
| P3 | "the custom style setting needs some form of identification to show which style is active on that cell active row" | The 20 `styN` rows are plain `button` elements; nothing reflects `SelectedCustomStyleKey` | A4's menu shape and `OnCustomStyleRowPick(IRibbonControl)` |

### R4.1 P1 — the second ink

#### R4.1.1 What is shipped, as facts

Read from [`gen-ribbon-glyphs.ps1:107`](../scripts/gen-ribbon-glyphs.ps1:107) and confirmed in the manifest: three pairs, seven roles.

| Pair | Light primary / accent | Dark primary / accent | Used by |
|---|---|---|---|
| `kroll-blue-sky-blue` | `#14487F` / `#4C9FC8` | `#4C9FC8` / `#14487F` | 22 pairs |
| `kroll-green-lime` | `#43B049` / `#C4D600` | `#C4D600` / `#43B049` | `refresh-chart`, `export-png` |
| `semantic-red` | `#E2665C` / `#14487F` | `#E2665C` / `#4C9FC8` | 4 Punch exceptions |

A seventh role, `neutral-light`/`neutral-dark`, is the single-colour path and is not part of a two-tone pair.

#### R4.1.2 The measured numbers

Definitions used throughout this section. `Y` is WCAG 2.1 relative luminance (IEC 61966-2-1 sRGB, 0.03928 knee). `CR(a,b) = (max(Ya,Yb)+0.05)/(min(Ya,Yb)+0.05)`. `L*` is CIE 1976 lightness. `H` is the HSV hue angle. All are computable from the declared RGB alone, so the PowerShell gate can enforce them without decoding a PNG.

**Ribbon backgrounds.** Light `#F3F2F1` (the Office light command surface), `Y = 0.8891`. Dark `#333333` (the Dark Gray ribbon), `Y = 0.0331`. Both are stated inputs to the rule, not sampled from a screenshot.

| Colour | Role | Y | L* | H (deg) | CR vs light bg | CR vs dark bg |
|---|---|---|---|---|---|---|
| `#14487F` | Kroll Blue | 0.0631 | 30.2 | 210.8 | 8.30 | 1.36 |
| `#4C9FC8` | Sky Blue | 0.3050 | 62.1 | 199.8 | 2.65 | 4.27 |
| `#43B049` | Kroll Green | 0.3272 | 63.9 | 123.3 | 2.49 | 4.54 |
| `#C4D600` | Lime Green | 0.5983 | 81.8 | 65.1 | 1.45 | 7.80 |
| `#E2665C` | Punch | 0.2644 | 58.5 | 4.5 | 2.99 | 3.78 |
| `#1F1F1F` | neutral-light | 0.0137 | 11.8 | n/a | 14.74 | 0.77 |
| `#F2F2F2` | neutral-dark | 0.8879 | 95.5 | n/a | 1.00 | 11.29 |

**What the numbers say about the owner's sentence.** The owner described the defect as similarity to the *background*. Luminance does not explain it: the rejected Sky Blue is **2.65:1** against the light ribbon, while the owner's named Kroll Green is **2.49:1** - the green is marginally *closer* in luminance. The property that actually separates them is **chromatic**: Sky Blue is 11.0 deg from the primary's hue, Kroll Green is 87.5 deg. A gate written as a background-contrast threshold alone cannot encode this complaint; it must also measure the accent against the primary. Revision 4 therefore states a background *floor* (to reject invisible accents) and a hue/lightness *separation* rule (to reject a lighter-or-darker twin), and says plainly which one the owner was reacting to.

The dark arm is worse than the owner has seen yet: the shipped dark accent is Kroll Blue on `#333333`, **1.36:1**. It is effectively invisible. The 2026-12-08 "swap roles on dark" rule produces this by construction, because the dark member of any blue pair is too dark for a dark ribbon.

#### R4.1.3 The new role, pair and family tables

**Roles (six; `lime-green` is retired because it was only an accent and fails the floor at 1.45:1 on light).** RGB is authoritative; the hexes are the same derived strings A7.1 used.

| Role | Hex | Meaning in the model |
|---|---|---|
| `kroll-blue` | `#14487F` | general-product primary on light |
| `sky-blue` | `#4C9FC8` | general-product primary on dark (same Kroll blue hue, lighter member) |
| `kroll-green` | `#43B049` | general-product **accent**, and the success primary |
| `neutral-light` | `#1F1F1F` | ink: neutral accent on light, single stroke on light |
| `neutral-dark` | `#F2F2F2` | paper: neutral accent on dark, single stroke on dark |
| `punch` | `#E2665C` | the four destructive/critical exceptions only |

**Pairs (four; `neutral` is the single path).**

| Pair | Light primary / accent | Dark primary / accent | Family |
|---|---|---|---|
| `blue-green` | `kroll-blue` / `kroll-green` | `sky-blue` / `kroll-green` | general |
| `green-neutral` | `kroll-green` / `neutral-light` | `kroll-green` / `neutral-dark` | success |
| `punch-neutral` | `punch` / `neutral-light` | `punch` / `neutral-dark` | destructive (exception) |
| `neutral` | `neutral-light` / `neutral-light` | `neutral-dark` / `neutral-dark` | system (single) |

**Why the accent differs by family.** The owner's instruction is "use a green or grey/white as the secondary". The blue family takes the green: it is the only accent that clears the hue-separation rule against a blue primary, and it is the owner's first-named option. The success family already spends green on the primary, and a green-on-green accent is the exact "lighter or darker version of the primary" the owner rejected, so its accent is the neutral. The destructive family takes the neutral too: a green accent on a red destructive icon sends the opposite signal, and the neutral is the owner's other named option. No icon carries a blue or lime *accent* any more.

#### R4.1.4 The contrast rule, stated as a testable predicate

`R0 - accent vocabulary.` `accentRole` must be one of `{kroll-green, neutral-light, neutral-dark}`; it must differ from `primaryRole`; when it is a neutral it must match the palette (`neutral-light` on light, `neutral-dark` on dark). Basis: the owner's own words, "use a green or grey/white as the secondary". This limb alone rejects every shipped blue and lime accent.

`R1 - accent visibility floor.` For each palette, `CR(accent, background) >= 2.4`. Basis: an engineering floor, **not** a WCAG pass. 2.4 is the largest 0.1 step below the lowest accepted accent (Kroll Green, 2.49 on light). It rejects Lime Green (1.45), Cool Gray `#A7A8A9` (1.92), white on light (1.00) and Kroll Blue on dark (1.36). It does not reject the shipped Sky Blue (2.65), which is why R2 exists. WCAG 2.1 SC 1.4.11 asks 3:1 for graphical objects; Kroll Green misses it by 0.51 and that gap is recorded as an owner-accepted trade-off (decision 3).

`R2 - ink separation.` If both roles are chromatic (HSV saturation >= 0.15), the circular hue distance must be `>= 40 deg`. If either role is neutral, `|L*(primary) - L*(accent)| >= 15`. Basis: not WCAG; it is the mechanical form of "do not use a lighter or darker version of the primary as the secondary", calibrated so the rejected pair fails (11.0 deg) and every proposed pair passes (minimum 76.5 deg chromatic, minimum 31.6 L* units neutral). The thresholds are owner-derived engineering constants and are named as such, not represented as an external standard.

`R3 - pixel proof (unchanged).` The existing segment test in [`check-ribbon-glyphs.ps1:254`](../scripts/check-ribbon-glyphs.ps1:254) still proves that every non-transparent pixel lies on the declared primary-to-accent segment within the premultiplied tolerance. R0-R2 constrain the *declaration*; R3 constrains the *pixels*.

#### R4.1.5 Which shipped pairs fail

| Pair | Palette | CR(accent, bg) vs 2.4 | Separation vs R2 | R0 accent vocabulary | Verdict |
|---|---|---|---|---|---|
| `kroll-blue-sky-blue` | light | 2.65 pass | 11.0 deg fail | Sky Blue not allowed | **fail - the owner's complaint** |
| `kroll-blue-sky-blue` | dark | 1.36 fail | 11.0 deg fail | Kroll Blue not allowed | **fail - invisible accent** |
| `kroll-green-lime` | light | 1.45 fail | 58.2 deg pass | Lime Green not allowed | **fail - invisible accent** |
| `kroll-green-lime` | dark | 4.54 pass | 58.2 deg pass | Kroll Green allowed | pass (the only shipped arm that does) |
| `semantic-red` | light | 8.30 pass | 153.6 deg pass | Kroll Blue not allowed | **fail R0** |
| `semantic-red` | dark | 4.27 pass | 153.6 deg pass | Sky Blue not allowed | **fail R0** |

This is the evidence behind the owner's reaction: the accent that looks like a smudge is the one 11 deg from the primary, and the dark palette hides its accent completely.

#### R4.1.6 What the new families measure

| Family | Palette | CR(primary, bg) | CR(accent, bg) | Separation | Result |
|---|---|---|---|---|---|
| general | light | 8.30 | 2.49 | 87.5 deg hue | pass |
| general | dark | 4.27 | 4.54 | 76.5 deg hue | pass |
| success | light | 2.49 | 14.74 | 52.2 L* | pass |
| success | dark | 4.54 | 11.29 | 31.6 L* | pass |
| destructive | light | 2.99 | 14.74 | 46.7 L* | pass |
| destructive | dark | 3.78 | 11.29 | 37.0 L* | pass |

The weakest numbers are deliberate and disclosed: the general primary on light (blue, 8.30) carries the shape, while its green accent is the owner's named colour; the success primary on light (green, 2.49) is a mid-tone that the neutral accent (14.74) keeps legible. The primary is not required to clear R1 because the accent and the stroke width carry the edge; requiring 3:1 for both inks would reject Microsoft's own mid-tone icon vocabulary.

**The literal "roles swapped" conflict.** A strict primary/accent swap of `blue-green` puts Kroll Blue in the dark accent slot, measured at 1.36:1 - the owner's defect inverted and worse. There is no two-colour pair with both members legible on both a light and a dark ribbon: a dark accent needs a light background and a light accent needs a dark one. Revision 4 therefore keeps the *semantic* roles stable (blue = general, green = success, red = destructive) and swaps the **lightness member of the blue family** (Kroll Blue on light, Sky Blue on dark) plus the **neutral value** (ink on light, paper on dark). This is a role swap of the neutral and a lightness adaptation within one brand hue, not a hue change. Decision 1 records it because it amends D5's approved pair set.

#### R4.1.7 The four Punch exceptions

All four stay, as six pairs: `remove|32`, `critical-span|32`, `critical-milestone|32`, `send-to-powerpoint|32`, `critical-span|16`, `critical-milestone|16`. None becomes unnecessary: the exception exists because the *primary* is Punch, outside the closed pair set, and that remains true. Their accents change from blue/sky to ink/paper because R0 forbids a blue accent; the Punch primaries and their written reasons are untouched. `critical-span` and `critical-milestone` join the exception set at 16 px because they now carry the same two-tone ink in the add-entity menu rows as on their large faces.

### R4.2 P2 — the complete audit and the accent-assignment rule

#### R4.2.1 The mechanical rule, so an icon cannot be missed again

The audit stops being a pair of prose tables. The generator's `$ink` entry for every `slug|size` gains a mandatory `Family` field, and the manifest carries it:

- **Every glyph above the neutral system set must declare a family** in `{general, success, destructive}`. A missing or unknown family is a hard failure in the generator's existing `$inkProblems` guard and in the gate.
- **A family with no accent is a hard failure.** Every non-system asset must declare at least one accent geometry index; the generator refuses an entry whose `Accent` array is empty, and the gate refuses a manifest asset whose `ink` is `Single`.
- **The system set is an explicit allowlist**, not a default. `$systemSlugs` names exactly 14 slugs; each must be 16 px, `Single`, `neutral`, and carry a written Microsoft-convention reason. A new slug that is not on the list cannot be single; a new slug added to the list must carry a reason and pass the exact-set test.
- **Family determines the pair mechanically.** `general -> blue-green`, `success -> green-neutral`, `destructive -> punch-neutral`. A family/pair mismatch fails, so a new icon cannot invent a pair.

The question "does this icon need an accent?" is therefore answered by the manifest entry, not by memory: if the slug is not on the 14-slug system allowlist, it must be two-tone at every size it ships. The gate fails closed on both sides - no role, or a role without an accent.

#### R4.2.2 The complete colour table, one row per manifest slug

`P` is the primary stroke, `A` the accent. `single` means one stroke colour; the accent column says whether the slug carries an accent. Hexes are the proposed manifest values for that palette. Sizes are the pairs the manifest already contains today (57 pairs).

**Family `general` - pair `blue-green` (26 slugs).**

| Slug | Sizes | Light P / A | Dark P / A | Accent |
|---|---|---|---|---|
| `initialise-sheet` | 32 | `#14487F` / `#43B049` | `#4C9FC8` / `#43B049` | yes |
| `repair` | 32 | `#14487F` / `#43B049` | `#4C9FC8` / `#43B049` | **yes - new** |
| `paste` | 32 | `#14487F` / `#43B049` | `#4C9FC8` / `#43B049` | yes |
| `undo` | 32 | `#14487F` / `#43B049` | `#4C9FC8` / `#43B049` | yes |
| `show-columns` | 32 | `#14487F` / `#43B049` | `#4C9FC8` / `#43B049` | yes |
| `scan` | 32 | `#14487F` / `#43B049` | `#4C9FC8` / `#43B049` | yes |
| `scaling` | 32 | `#14487F` / `#43B049` | `#4C9FC8` / `#43B049` | yes |
| `duration-mode` | 32 | `#14487F` / `#43B049` | `#4C9FC8` / `#43B049` | yes |
| `copy-editable` | 32 | `#14487F` / `#43B049` | `#4C9FC8` / `#43B049` | yes |
| `theme-settings` | 32 | `#14487F` / `#43B049` | `#4C9FC8` / `#43B049` | yes |
| `duplicate-chart` | 32 | `#14487F` / `#43B049` | `#4C9FC8` / `#43B049` | yes |
| `page-portrait` | 32 | `#14487F` / `#43B049` | `#4C9FC8` / `#43B049` | yes |
| `page-landscape` | 32 | `#14487F` / `#43B049` | `#4C9FC8` / `#43B049` | yes |
| `slide-16x9` | 32 | `#14487F` / `#43B049` | `#4C9FC8` / `#43B049` | yes |
| `slide-4x3` | 32 | `#14487F` / `#43B049` | `#4C9FC8` / `#43B049` | yes |
| `add-activity` | 16, 32 | `#14487F` / `#43B049` | `#4C9FC8` / `#43B049` | yes at both sizes |
| `add-milestone` | 16, 32 | `#14487F` / `#43B049` | `#4C9FC8` / `#43B049` | yes at both sizes |
| `delineator` | 16, 32 | `#14487F` / `#43B049` | `#4C9FC8` / `#43B049` | yes at both sizes |
| `spacer` | 16, 32 | `#14487F` / `#43B049` | `#4C9FC8` / `#43B049` | yes at both sizes |
| `splitter` | 16, 32 | `#14487F` / `#43B049` | `#4C9FC8` / `#43B049` | yes at both sizes |
| `procurement` | 16, 32 | `#14487F` / `#43B049` | `#4C9FC8` / `#43B049` | yes at both sizes |
| `span-delay` | 16, 32 | `#14487F` / `#43B049` | `#4C9FC8` / `#43B049` | yes at both sizes |
| `circle-dashed` | 16, 32 | `#14487F` / `#43B049` | `#4C9FC8` / `#43B049` | yes at both sizes |
| `chart-title` | 16 | `#14487F` / `#43B049` | `#4C9FC8` / `#43B049` | **yes - new** |
| `diagnostics` | 16 | `#14487F` / `#43B049` | `#4C9FC8` / `#43B049` | **yes - new** |
| `open-log` | 16 | `#14487F` / `#43B049` | `#4C9FC8` / `#43B049` | **yes - new** |

**Family `success` - pair `green-neutral` (3 slugs).**

| Slug | Sizes | Light P / A | Dark P / A | Accent |
|---|---|---|---|---|
| `validate` | 16 | `#43B049` / `#1F1F1F` | `#43B049` / `#F2F2F2` | **yes - new** |
| `refresh-chart` | 32 | `#43B049` / `#1F1F1F` | `#43B049` / `#F2F2F2` | yes |
| `export-png` | 32 | `#43B049` / `#1F1F1F` | `#43B049` / `#F2F2F2` | yes |

**Family `destructive` - pair `punch-neutral`, exception (4 slugs, 6 pairs).**

| Slug | Sizes | Light P / A | Dark P / A | Accent |
|---|---|---|---|---|
| `remove` | 32 | `#E2665C` / `#1F1F1F` | `#E2665C` / `#F2F2F2` | yes |
| `critical-span` | 16, 32 | `#E2665C` / `#1F1F1F` | `#E2665C` / `#F2F2F2` | yes at both sizes |
| `critical-milestone` | 16, 32 | `#E2665C` / `#1F1F1F` | `#E2665C` / `#F2F2F2` | yes at both sizes |
| `send-to-powerpoint` | 32 | `#E2665C` / `#1F1F1F` | `#E2665C` / `#F2F2F2` | yes |

**Family `system` - single, 16 px only (14 slugs).**

| Slug | Size | Light stroke | Dark stroke | Accent |
|---|---|---|---|---|
| `column-visible` | 16 | `#1F1F1F` | `#F2F2F2` | single |
| `column-hidden` | 16 | `#1F1F1F` | `#F2F2F2` | single |
| `cell-lock-closed` | 16 | `#1F1F1F` | `#F2F2F2` | single |
| `cell-lock-open` | 16 | `#1F1F1F` | `#F2F2F2` | single |
| `chart-lock-closed` | 16 | `#1F1F1F` | `#F2F2F2` | single |
| `chart-lock-open` | 16 | `#1F1F1F` | `#F2F2F2` | single |
| `promote` | 16 | `#1F1F1F` | `#F2F2F2` | single |
| `demote` | 16 | `#1F1F1F` | `#F2F2F2` | single |
| `move-up` | 16 | `#1F1F1F` | `#F2F2F2` | single |
| `move-down` | 16 | `#1F1F1F` | `#F2F2F2` | single |
| `expand-all` | 16 | `#1F1F1F` | `#F2F2F2` | single |
| `collapse-all` | 16 | `#1F1F1F` | `#F2F2F2` | single |
| `calendar` | 16 | `#1F1F1F` | `#F2F2F2` | single |
| `warnings` | 16 | `#1F1F1F` | `#F2F2F2` | single |

Count check: 26 general + 3 success + 4 destructive + 14 system = **47 slugs**, shipping **57 pairs** (29 at 32 px, 28 at 16 px): 43 two-tone and 14 single. Every one of the 114 manifest entries is classified by exactly one row above.

#### R4.2.3 Every currently monochrome icon, and its disposition

Today's single-colour set is 29 pairs: all 28 at 16 px plus `repair|32` ([`gen-ribbon-glyphs.ps1:556`](../scripts/gen-ribbon-glyphs.ps1:556)).

| Slug (size today) | Decision | Reason |
|---|---|---|
| `repair` (32) | **gain** | Owner named it; it is a large Fix face beside coloured large faces |
| `validate` (16) | **gain** | Product glyph; a green check is the conventional validate signal and it sits beside the large Repair face |
| `add-activity`, `add-milestone`, `delineator`, `spacer`, `splitter`, `procurement`, `span-delay`, `circle-dashed` (16) | **gain** | Product glyphs, and each is the menu-row twin of a two-tone 32 px primary; the mono row beside the coloured face is the inconsistency the owner saw |
| `critical-span`, `critical-milestone` (16) | **gain** | Same twin-of-a-two-tone-primary rule; they join the Punch exception at 16 px |
| `chart-title`, `diagnostics`, `open-log` (16) | **gain** | Product glyphs naming this add-in's own features, not a universal system action |
| `column-visible`, `column-hidden` | stay single | State tick vs dash; the shape carries the state and colour would add nothing |
| `cell-lock-closed/open`, `chart-lock-closed/open` | stay single | State padlocks; the shackle carries the state and red/green at 16 px is the least legible size in the set |
| `promote`, `demote`, `move-up`, `move-down`, `expand-all`, `collapse-all` | stay single | Outline/tree navigation, the Microsoft monochrome convention; Excel's own outline buttons are single-colour |
| `calendar` | stay single | A date-picker system glyph; the shared slug also serves two controls and no state |
| `warnings` | stay single | The system warning triangle; the triangle plus exclamation carries the meaning and the product claims no amber |

After this revision the only still-mono glyphs are the 14 system slugs. Any icon the owner still perceives as flat after this change is either one of those by design or a rendering-size artefact, not an unaudited product glyph.

#### R4.2.4 The `repair|32` correction and the empty exclusion set

The Revision 3 note in §A7.2 kept `repair|32` neutral because table A named 28 pairs. The owner has now named it, so:

- `repair|32` moves to family `general`, pair `blue-green`. **It is the one glyph whose geometry must change**: Lucide's `wrench` is a single `d` path ([`gen-ribbon-glyphs.ps1:154`](../scripts/gen-ribbon-glyphs.ps1:154)), and the generator accents whole geometry items, so a one-item glyph cannot be two-tone. The path is split at the jaw/handle joint into two items that reproduce the same silhouette under round caps (the two caps overlap at the cut); the handle becomes accent item `(2)`. This is an identity-preserving split, not a redesign, and it is the only geometry edit in the revision; the 32 px PNG review includes it. Its written exclusion reason is deleted.
- The **excluded set becomes empty**. There is no longer any `repair\|32`-style opt-out: every 32 px asset is `TwoTone` and every 16 px asset is `TwoTone` unless it is one of the 14 system slugs. The `excluded` field is removed from the manifest (schema `version: 2`), [`Test-ExcludedSet`](../scripts/check-ribbon-glyphs.ps1:238) is deleted, and the final review's finding 2 closes by construction rather than by a tighter set.
- No other icon is missing from the manifest: the 114 entries were re-derived from the generator's control/state tables and the 47-slug list above is the complete set. The audit could not find a second `repair`-class omission; the images were not available to this session, so anything the images show beyond `repair` must be a 16 px product row, and those are all covered by R4.2.3.

#### R4.2.5 Asset ledger

| Measure | Before | After |
|---|---|---|
| Manifest entries | 114 | 114 |
| Pairs at 32 px | 29 (28 two-tone + `repair` single) | 29, all two-tone |
| Pairs at 16 px | 28, all single | 28 (14 two-tone + 14 single) |
| Two-tone pairs | 28 | 43 |
| Single pairs | 29 | 14 |
| PNG files changed | - | 86 (43 pairs x 2 palettes) |
| PNG files byte-identical | - | 28 (14 system pairs x 2) |
| Pairs gaining an accent for the first time | - | 15 (`repair\|32` plus 14 at 16 px) |
| New or deleted PNGs | - | 0 |

`gen-ribbon-glyphs.ps1 -Verify` must still print `verify: 114/114 byte-identical` after regeneration; the count does not move, only the bytes.

### R4.3 P3 — the active-style indicator

#### R4.3.1 The single source of truth that must be reused

The active row's style is already derived once, in [`RibbonDropdownProjection.GetCustomStyleSelectedIndex`](../src/GanttCreator.AddIn/RibbonDropdownProjection.cs:171):

1. `RibbonState.CustomStyleSelectionAvailable` is true only when the selection resolves to exactly one table body row whose type carries a style key ([`RibbonState.cs:105`](../src/GanttCreator.AddIn/RibbonState.cs:105)).
2. `RibbonState.SelectedCustomStyleKey` is that row's stored `StyleKey`, or null when the cell is blank or a built-in preset ([`RibbonState.cs:112`](../src/GanttCreator.AddIn/RibbonState.cs:112)).
3. `GetCustomStyleSelectedIndex` returns `index + 1` for the matching entry in `CustomStyleOptions`, otherwise **0** - the `None` row ([`RibbonDropdownProjection.cs:171`](../src/GanttCreator.AddIn/RibbonDropdownProjection.cs:171)).
4. `RibbonStateService.GetCustomStyleSelectedIndex()` is a pure read of that projection ([`RibbonStateService.State.cs:2049`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:2049)).
5. `IsCustomStyleMenuAvailable` is the single availability predicate: workbook + initialised + Gantt sheet + one eligible style-key row + at least one user style ([`RibbonState.cs:440`](../src/GanttCreator.AddIn/RibbonState.cs:440)).

The indicator must be `index == GetCustomStyleSelectedIndex()` gated by `IsCustomStyleMenuAvailable()`. It must not look at `SelectedCustomStyleKey`, `CustomStyleOptions` or the selection again; that would be a second derivation and a second chance to disagree.

#### R4.3.2 Candidate verification

| Candidate | Legal? | Verdict |
|---|---|---|
| `toggleButton` rows with `getPressed` | **Yes.** `getPressed` is documented on `CT_ToggleButtonRegular`; the type is "referenced by ... CT_MenuRegular", so a `toggleButton` is a legal `menu` child in this document's `2009/07/customui` namespace ([ToggleButtonRegular Class](https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.togglebuttonregular?view=openxml-3.0.1), [ToggleButton.GetPressed](https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.togglebutton.getpressed?view=openxml-3.0.1)). | **Chosen.** It is Excel's checked-menu-item idiom: pressed renders as a check against the row, `getPressed` is re-queried on invalidation, and the row keeps `getLabel`/`getVisible`/`getEnabled` unchanged. |
| Keep `button`, carry the state in `getLabel` | Legal, but weaker. A suffix such as `" (current)"` is ASCII and allowed, but it changes every label projection, needs a new label test dimension, and identifies the state only by reading text. Unicode tick characters are forbidden by this repository. | Rejected: more test churn than the element change, and visually weaker. |
| `checkBox` rows with `getPressed` | Legal as a menu child, same arity delta as `toggleButton`, but a checkbox is the idiom for *independent* toggles. Clicking an already-checked style would uncheck it with no defined "unassign" meaning. | Rejected: wrong control semantics. |
| `labelControl` indicator row | **Illegal** as a `menu` child (F-M2, F-M3). | Rejected. |
| Titled `menuSeparator` | Documented, but the menu's only child is never a separator here, and a title is not a checked state. | Rejected. |

#### R4.3.3 The chosen design

XML for every `styN` row ([`Ribbon.xml:182`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:182) is the first):

```xml
<toggleButton id="sty1" keytip="S1" ... getLabel="GetCustomStyleRowLabel" getVisible="GetCustomStyleRowVisible" getEnabled="GetCustomStyleRowEnabled" getPressed="GetCustomStyleRowPressed" onAction="OnCustomStyleRowPick"/>
```

Callbacks (one public host method and one internal seam each, matching the existing pattern):

```csharp
public bool GetCustomStyleRowPressed(IRibbonControl control)
    => GetCustomStyleRowPressed(control, RibbonStateService.Instance);

internal static bool GetCustomStyleRowPressed(IRibbonControl? control, RibbonStateService stateService)
{
    ArgumentNullException.ThrowIfNull(stateService);
    int index = CustomStyleRowIndex(control);
    return index >= 0
        && RibbonGetter.Read(
            stateService,
            s => s.IsCustomStyleMenuAvailable() && index == s.GetCustomStyleSelectedIndex(),
            false);
}

public void OnCustomStyleRowPick(IRibbonControl control, bool pressed)
    => OnCustomStyleRowPick(control, RibbonStateService.Instance);
```

`getPressed` semantics: true only for the one visible row whose zero-based registry index equals `GetCustomStyleSelectedIndex()`, and only while `IsCustomStyleMenuAvailable()` is true. At most one row is ever pressed because the projection returns one index.

`onAction` semantics: the `pressed` argument is **ignored**. A `toggleButton` reports the state it has just toggled to, so clicking the already-pressed row reports `false`; the handler still assigns that row's style rather than clearing it. `SetCustomStyleKey` calls `Refresh()` ([`RibbonStateService.State.cs:2071`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:2071)), which invalidates the ribbon, so `getPressed` is re-queried and the row returns to pressed. A checkmark that flickers off between the click and the invalidation is a live observation to record, not a design change.

`RibbonCallbackSignatureTests` already declares `("*","getPressed",[IRibbonControl],bool)` and `("toggleButton","onAction",[IRibbonControl,bool],void)` ([`RibbonCallbackSignatureTests.cs:52`](../tests/GanttCreator.AddIn.Tests/RibbonCallbackSignatureTests.cs:52)), so no new rules are added; the public action simply takes the two-argument shape the table already expects.

#### R4.3.4 The edge cases, stated exactly

| State | Menu | `getPressed` |
|---|---|---|
| No workbook, or the active sheet is not a Gantt chart sheet | All rows hidden (`GetCustomStyleRowVisible` false) | false for every row |
| Gantt sheet, but the selection is not exactly one style-bearing row | Row 1 visible, rows 2-20 follow the registry, all **disabled** | false for every row - the menu refuses to claim a style for a cell that has no style key |
| Eligible row, `StyleKey` blank or a built-in preset (`SelectedCustomStyleKey` null), and at least one user style exists | Visible and enabled | `sty1` (`None`) pressed; all others false - "no custom style" is the truth. With zero user styles the whole menu is unavailable, so every row is unpressed as in the second case |
| Eligible row with a custom style present in `CustomStyleOptions` | Visible and enabled | the matching `styN` pressed; all others false |
| Eligible row naming a style key that is no longer in `CustomStyleOptions` (deleted or renamed) | Visible and enabled | `sty1` (`None`) pressed; the stale key is not assignable, and the projection already maps it to index 0 |
| Eligible row whose style is the 20th user style or later | Rows stop at `sty20`; that style is not offered | **no row pressed** - the index is beyond the visible bank, so no row can claim it. This is the pre-existing 20-row limit, not a new one |

#### R4.3.5 The contract delta

| Contract | Today | After |
|---|---|---|
| Command ids | 99 | **99** (ids unchanged) |
| Gate-map entries | 112 | **112** (`getEnabled` unchanged on every row) |
| `button` elements | 85 | **65** |
| `toggleButton` elements | 7 | **27** |
| Style rows | 20 | 20, all `toggleButton` |
| Splits / `onAction` distinct / `onChange` / groups / galleries | 13 / 46 / 2 / 8 / 0 | **unchanged** |
| `OnCustomStyleRowPick` public arity | `(IRibbonControl)` | `(IRibbonControl, bool)` |
| New callback | - | `GetCustomStyleRowPressed(IRibbonControl) -> bool` |
| `ExpectedCommandIds` / `ExpectedGateMap` | 99 / 112 | **unchanged sets** |

The type change is the whole contract delta: no id, gate, split, action name, group or gallery moves. The two lists that must be edited are the menu-row queries that select `button`, not the counts.

### R4.4 Test and gate deltas

#### R4.4.1 Generator (`gen-ribbon-glyphs.ps1`)

| Site | Delta |
|---|---|
| `$inkRoles` [:92](../scripts/gen-ribbon-glyphs.ps1:92) | drop `lime-green`; keep blue, sky, green, punch, neutrals (6 roles) |
| `$pairings` [:107](../scripts/gen-ribbon-glyphs.ps1:107) | replace the three pairs with `blue-green`, `green-neutral`, `punch-neutral`; keep `neutral` |
| `$ink` [:523](../scripts/gen-ribbon-glyphs.ps1:523) | add `Family` to every entry; move all 29 32 px entries to their family pair; move 14 product 16 px entries to `TwoTone`; keep 14 system entries `neutral`/`Single` with a written reason; replace the `repair` exclusion with `general` + accent `(2,3)` |
| `$inkProblems` guard [:742](../scripts/gen-ribbon-glyphs.ps1:742) | fail on a missing/unknown family, a non-system entry with no accent, or a system entry with an accent |
| Manifest emit [:792](../scripts/gen-ribbon-glyphs.ps1:792) | `version: 2`; add `family`; remove `excluded` |
| Accent indices at 16 px | reuse the 32 px list for a slug that ships at both sizes; new 16-only lists: `validate` `(1,2,3)` so the checks stay green, `chart-title` `(2)`, `diagnostics` `(2)`, `open-log` `(4,5)` |
| `repair` geometry [:154](../scripts/gen-ribbon-glyphs.ps1:154) | split the single Lucide `wrench` path into jaw `(1)` and handle `(2)` at the joint; accent `(2)`; the only geometry change in the revision |

#### R4.4.2 Gate (`check-ribbon-glyphs.ps1`)

| Site | Delta |
|---|---|
| `$manifestVersion` [:72](../scripts/check-ribbon-glyphs.ps1:72) | 1 -> **2** |
| `$approvedRoles` [:78](../scripts/check-ribbon-glyphs.ps1:78) | drop `lime-green`; keep the other six |
| `$approvedTwoTonePairs` [:90](../scripts/check-ribbon-glyphs.ps1:90) | replace with the family map `general=blue-green`, `success=green-neutral`, `destructive=punch-neutral` |
| `$exceptionKeys` [:91](../scripts/check-ribbon-glyphs.ps1:91) | **six** keys: `critical-milestone\|16`, `critical-milestone\|32`, `critical-span\|16`, `critical-span\|32`, `remove\|32`, `send-to-powerpoint\|32` |
| `$excludedKeys` / `Test-ExcludedSet` [:96](../scripts/check-ribbon-glyphs.ps1:96), [:238](../scripts/check-ribbon-glyphs.ps1:238) | **deleted**; a 32 px `Single` is now always a failure |
| `$singleOnlySlugs` [:97](../scripts/check-ribbon-glyphs.ps1:97) | becomes `$systemSlugs` with the 14 slugs; exact-set test added, mirroring `Test-ExceptionSet` |
| `Test-DeclaredInk` [:142](../scripts/check-ribbon-glyphs.ps1:142) | replace the size-driven rules with family-driven rules; add R0/R1/R2 calls; require `family` and drop `excluded` |
| New `Test-AccentRole`, `Test-AccentContrast`, `Test-InkSeparation` | R0/R1/R2, each returning a problem string; called per manifest asset |
| `$requiredFields` [:705](../scripts/check-ribbon-glyphs.ps1:705) | add `family`, remove `excluded` |
| Self-tests [:512](../scripts/check-ribbon-glyphs.ps1:512) | keep the good/bad two-tone and Single tests; replace the `excluded` tests with: a 32 px `Single` fails; a missing family fails; a system slug declared `TwoTone` fails; a general slug declared `Single` fails; a blue accent fails R0; lime fails R1; blue-vs-sky fails R2; blue-vs-green passes; a neutral accent with a 10-unit L* gap fails and a 40-unit gap passes; a 15th system slug fails the exact-set test |
| Output line [:821](../scripts/check-ribbon-glyphs.ps1:821) | unchanged: `OK: 44 control(s) and 114 glyph asset(s) ...` |
| `check-ribbon-icons.ps1` | unchanged |

#### R4.4.3 C# tests

| File | Pin | Today | New value |
|---|---|---|---|
| [`RibbonLayoutContractTests.cs:557`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:557) | menu row ids | `menu.Elements(ns + "button")` | `menu.Elements(ns + "toggleButton")` |
| [`RibbonLayoutContractTests.cs:570`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:570) | row attributes | loops `button` | loops `toggleButton`, plus `getPressed="GetCustomStyleRowPressed"` |
| [`GanttRibbonXmlTests.cs:171`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:171) | row attributes | loops `button` | loops `toggleButton`, plus `getPressed` |
| [`GanttRibbonXmlTests.cs:504`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:504) | ordered gated pin | `.. CustomStyleRowIds()` after `ThemeSettings` | move the spread to after `OpenLog` ([:545](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:545)) and before `DurationModeCalendar` ([:549](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:549)), because the query groups buttons first and `toggleButton`s second |
| [`RibbonLayoutContractTests.cs:342`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:342), `:437`, `:591` | 99 / 112 / 13 | unchanged | **unchanged** |
| [`RibbonCallbackSignatureTests.cs`](../tests/GanttCreator.AddIn.Tests/RibbonCallbackSignatureTests.cs:177) | new fact | - | `The_style_row_action_has_the_toggleButton_signature` asserts the public method takes `(IRibbonControl, bool)` |
| [`CustomStyleRibbonTests.cs`](../tests/GanttCreator.AddIn.Tests/CustomStyleRibbonTests.cs:360) | existing selected-index facts | pass | unchanged; the indicator reuses them |
| New facts | `The_style_row_pressed_state_projects_the_active_style`, `..._is_false_when_the_selection_is_unavailable`, `..._falls_back_to_none_for_a_builtin_or_missing_key`, `..._matches_no_row_past_the_twentieth_style`, `The_style_row_action_ignores_the_toggle_state_and_still_assigns` | - | pin the six edge cases in R4.3.4 and the ignored `pressed` argument |
| [`RibbonTestSupport.cs:88`](../tests/GanttCreator.AddIn.Tests/RibbonTestSupport.cs:88) | unlabelled-control sweep | selects `button` only | either leave as-is (the rows carry `getLabel`, not `label`) or extend the sweep to `toggleButton` with a `getLabel is null` filter; do not add the rows to the labelled set |
| `RibbonGlyphAssetsTests` | asset existence | unchanged | unchanged; ink is PowerShell-gated |

#### R4.4.4 Scripts and docs

- `verify-quick.ps1:112` and `verify.ps1` are unchanged; `-Verify` is unchanged and must print 114/114.
- `docs/02-ARCHITECTURE.md:320` gains the family rule and the R0/R1/R2 predicate; `docs/STATUS.md` records the R5.29 commit ids; `docs/REPO-MAP.md` is unchanged (no boundary or command moves).
- The R5.28 work item gains a successor pointer to R5.29; it is not rewritten.
- Final review findings 1, 3, 4, 5, 6 and 7 remain open and are **not** part of this revision. Finding 2 (the open `excluded` set) closes because the set is deleted, not tightened.

### R4.5 Decisions required

1. **Ratify the new closed pair set.** `blue-green` / `green-neutral` / `punch-neutral` replace `kroll-blue-sky-blue` / `kroll-green-lime` / `semantic-red`; `lime-green` is retired; the dark general primary is Sky Blue rather than Kroll Blue. This amends the 2026-12-08 D5 approval and is required because a literal primary/accent swap puts Kroll Blue at 1.36:1 on the dark ribbon. Recommendation: ratify as stated.
2. **Confirm the 16 px product-icon expansion.** 14 product glyphs currently single gain an accent; the 14 system glyphs stay single. This follows from "assume the audit was incomplete" and from "product icons that sit beside them should not look unfinished", but the owner only named `repair`. Recommendation: confirm; if declined, the colour table drops the 16 px two-tone column and only `repair|32` changes.
3. **Accept the green accent below WCAG non-text contrast.** Kroll Green measures 2.49:1 against the Office light ribbon; WCAG 2.1 SC 1.4.11 asks 3:1. The neutral accent would clear it (14.74:1) but is a tonal variant of the blue primary - the "lighter or darker" defect the owner rejected. Recommendation: keep green, record the 0.51 gap as an owner-accepted trade-off in the manifest reason; the alternative is to authorise a darker green, which would be a new brand value and a new D5-level ruling.

### R4.6 Increment order and exclusions

Two commits, both after the current R5.28 record:

| Order | Commit theme | Scope | Why here |
|---|---|---|---|
| 1 | `feat: mark the active custom style in the theme menu` | R4.3 + R4.4.3 | Small diff, the only contract-shape change; review it while it is isolated. No assets. |
| 2 | `fix: recolour the ribbon icon palette and repair the 16px product glyphs` | R4.1 + R4.2 + R4.4.1 + R4.4.2 | 86 regenerated PNGs, manifest v2 and the gate rewrite; must be alone with a human visual review, like the original A7 commit |

**Excluded:** no change to `spbSize`/`btnSizeSetup` or `spbThemeSettings`/`btnThemeSettings` beyond the theme icon's ink; no new command, split, gallery, menu child type outside the 20 style rows, dependency, permission or workbook-schema value; no 16 px recolour of the 14 system slugs; no change to the four Punch primaries or their written reasons; no analyzer suppression, `Thread.Sleep`, `Task.Run` around COM, test deletion or threshold loosening.

**Live gate:** light and dark Office themes at 100/150/200 % DPI for the 43 two-tone pairs; the theme menu with 0, 1 and 20 styles and with a non-style cell selected (the checkmark must be absent); a click on the active row (must stay checked after the invalidation); and the owner's eye on the green accent before the colour commit is declared done. No screenshot is accepted as proof of a RibbonX rule.

## Revision 5 — owner neutral-first colour ruling

**Status:** plan only, 2026-12-09. This revision changes the *composition* of the icon set, not only its hexes: the general mass of every icon becomes neutral, colour is confined to the declared secondary section, and exactly two icons are one solid hue. Revisions 1-4 stay as history; R5.10 is the itemised register of every Revision 4 statement this section supersedes. Revision 4 was never implemented, so the generator moves from the shipped `version: 1` manifest straight to `version: 3`; R4's planned v2 is never emitted.

**Owner ruling (verbatim, 2026-12-09):**

> "Same, but use Forest Green #215732 instead of Kroll Green for better contrast on light themes, accepting it is off the primary palette. readable contrast is key, secondary colours are acceptable to achieve this. the alternative can be grey or dark drey/black for the general primary sections of the icons and primary colours on the secondary sections of the icons that have secondary sections. and then have refresh as one solid green, remove as a red, that may look more professional that a multicolour rainbow effect that is currently happening"

**Inputs read:** Revision 4 above (R4.0-R4.6), [`ribbon-glyph-manifest.json`](../scripts/ribbon-glyph-manifest.json:1) (v1, 114 assets), [`gen-ribbon-glyphs.ps1`](../scripts/gen-ribbon-glyphs.ps1:92) (`$inkRoles`, `$pairings`, `$glyphs`, `$ink`, `Save-Glyph`), [`check-ribbon-glyphs.ps1`](../scripts/check-ribbon-glyphs.ps1:72) (`$approvedRoles`, `$exceptionKeys`, `Test-DeclaredInk`, `$requiredFields`), and the shipped asset baseline (`9e8b5df`, R5.28 increment 7).

**Not reopened (owner-approved):** the sizing split (`spbSize` / `btnSizeSetup`), the theme settings button (`spbThemeSettings` / `btnThemeSettings`), the page-setup form (A2/A3/A5/A6), and the 16 px product expansion Revision 4 established. R5 changes *which ink* each face uses, plus the two solid decisions. No control, size, glyph geometry except `repair`, or RibbonX element moves.

**Work item:** **R5.29**, the number Revision 4 reserved; its planned colour model is replaced before implementation, so R5.28 keeps its record and only one successor exists.

### R5.0 The ruling as five testable invariants

| # | Owner's words | Invariant R5 must enforce | Carried by |
|---|---|---|---|
| N1 | "grey or dark drey/black for the general primary sections" | Every non-solid face's primary mass is one of two neutral hexes | manifest `role` + `primaryRole`; gate R0, R2 |
| N2 | "primary colours on the secondary sections of the icons that have secondary sections" | Colour appears only on declared accent items, and at most one accent per icon | manifest `accentRoles`; gate R0, R3 |
| N3 | "use Forest Green #215732 instead of Kroll Green" | No Kroll Green `#43B049` and no Lime `#C4D600` survives anywhere | `$approvedRoles` |
| N4 | "refresh as one solid green, remove as a red" | Exactly two single-hue icons, on an exact allowlist | `$solidSlugs` exact-set test |
| N5 | "readable contrast is key, secondary colours are acceptable to achieve this" | Every declared ink clears a measured floor against the ribbon it is drawn on | gate R1 |

The change of composition, stated once: Revision 4's 34 `general` pairs each used **two** chromatic inks (blue primary + green accent). Revision 5's 36 `general` pairs use **one** chromatic ink on a neutral mass. Pairs with two chromatic inks go from 34 to **0**; the largest number of chromatic hues in any one icon goes from 2 to **1**.

### R5.1 The neutral ramp

#### R5.1.1 The two neutrals, and why there are exactly two

The ramp is the shipped pair, carried unchanged: `neutral-light` `#1F1F1F` and `neutral-dark` `#F2F2F2`. They are not new brand values; they are the values ADR-0063 already measured, and keeping them is what makes the 28 system assets stay byte-identical (R5.9).

The count is two because state is not carried by grey. Every state distinction in the system set is geometric (tick vs dash, shackle open vs closed, arrow direction), and every secondary section is either a colour accent or the two solid decisions. A third or fourth grey would have no semantic job, so none is added. The owner's "grey or dark grey/black" is satisfied by the black end; a mid-grey is explicitly rejected because it would reduce mass contrast (R2) and regenerate all 114 assets for no legibility gain.

#### R5.1.2 Measured

`Y` is WCAG 2.1 relative luminance (IEC 61966-2-1 sRGB, 0.03928 knee); `CR(a,b) = (max(Ya,Yb)+0.05)/(min(Ya,Yb)+0.05)`; `L*` is CIE 1976 lightness. Ribbon backgrounds are the stated inputs from R4.1.2: light `#F3F2F1`, `Y = 0.8891`; dark `#333333`, `Y = 0.0331`.

| Neutral | Role | Hex | Y | L* | CR vs own ribbon | CR vs the other ribbon | CR vs the other neutral |
|---|---|---|---|---|---|---|---|
| Light mass | `neutral-light` | `#1F1F1F` | 0.0137 | 11.8 | **14.74** (light) | 1.30 (dark) | 14.72 |
| Dark mass | `neutral-dark` | `#F2F2F2` | 0.8879 | 95.5 | **11.29** (dark) | 1.00 (light) | 14.72 |

The cross-ribbon numbers are the proof that one neutral cannot serve both themes: the light mass all but disappears on the dark ribbon (1.30) and the dark mass disappears on the light ribbon (1.00). The ramp is therefore a **role pair**, not a single grey with a tint.

### R5.2 The accent set

#### R5.2.1 Three accents survive; two are retired

| Accent | Light member | Dark member | Users | Why it survives |
|---|---|---|---|---|
| Brand blue | `kroll-blue` `#14487F` | `sky-blue` `#4C9FC8` | 28 `general` slugs, 36 pairs | The owner asked for "primary colours on the secondary sections"; without it the 28 general faces have no colour at all, which reads as the missed-icon defect in a new form. It is the one general-emphasis hue. |
| Forest green | `forest-green` `#215732` | `forest-green-lift` `#46B56A` | `refresh-chart` (solid), `validate` (accent), 2 pairs | Owner-named replacement for Kroll Green; the only affirmative/success hue. Two users is the smallest possible footprint for a named semantic. |
| Punch red | `punch` `#E2665C` | `punch` `#E2665C` | `remove` (solid), `critical-span`, `critical-milestone`, 5 pairs | Owner-named ("remove as a red"); reserved for destructive or critical meaning only, so it is semantic and not decorative. |

Retired by this revision:

- **`kroll-green` `#43B049`** - replaced by Forest Green on the owner's explicit instruction. It survives nowhere: the dark green is a lifted Forest hue, not Kroll Green (hue 139.5 deg vs Kroll Green's 123.3 deg).
- **`lime-green` `#C4D600`** - already retired in R4 for failing the floor at 1.45:1; R5 confirms the retirement.
- **`neutral-light` / `neutral-dark` as accents** - R4's success and destructive families used the neutral as the accent. Under neutral-first the neutral is the mass, so a neutral accent is meaningless. The role pair now owns the mass only.
- **Blue as an accent on light stays `kroll-blue`, never `sky-blue`** - Sky Blue measures 2.65 on light and would fail R1; it is the dark member only.

#### R5.2.2 Is the general-emphasis accent needed at all?

Yes, and the reason is the owner's own sentence rather than a preference. He asked for "primary colours on the secondary sections of the icons that have secondary sections". Delete the general accent and 28 faces become single neutral at every size: the ribbon would read as an all-grey set with two green and three red exceptions, which is a different instruction from the one he gave. The fallback is mechanical and cheap if he reverses: `general -> neutral` in the role map, and 36 two-tone pairs become neutral singles. It is not adopted because it removes the "primary colours on the secondary sections" half of the ruling.

### R5.3 The contrast rule, restated

R4's R1 and R2 are **retained and re-parameterised**, not replaced. R4's R0 grows into a closed vocabulary, and one new rule (R3) encodes the composition change. All thresholds remain owner-derived engineering constants unless a WCAG citation is given.

`R0 - closed vocabulary.` The manifest must declare, per asset, a `role` in `{general, affirmative, critical, system, solid-affirmative, solid-destructive}` and an `accentRoles` array of length 0 or 1. The primary role must be `neutral-light` on light and `neutral-dark` on dark for the first four roles; `forest-green` / `forest-green-lift` for `solid-affirmative`; `punch` for `solid-destructive`. Accent roles must come from the closed set `{kroll-blue, sky-blue, forest-green, forest-green-lift, punch}`, and the member must match the palette. **Measures:** set membership, not contrast.

`R1 - ink-on-ribbon floor.` For each palette and each declared ink, `CR(hex, background) >= 2.9`. **Measures:** the smallest mark against the surface it is drawn on. **Basis:** the highest 0.1 step below the weakest approved accent (Punch, 2.99), the same construction R4 used for 2.4 (below R4's weakest, 2.49). It **rises** from 2.4 because the accent now carries the entire chromatic signal: R4's accent could lean on a coloured primary for contrast, R5's cannot. WCAG 2.1 SC 1.4.11 asks 3:1; Punch on light misses it by 0.01 and every other ink clears it (R5.11).

`R2 - ink separation.` Retained from R4.1.4 unchanged: if either role is neutral, `|L*(primary) - L*(accent)| >= 15`. The hue clause (`>= 40 deg` when both are chromatic) is retained but dormant, because R0 forces the primary achromatic. **Measures:** whether the accent is a tonal twin of the mass. **Measured minimum:** 18.4 L* units (blue on light), 3.4 above the floor.

`R3 - one accent.` `accentRoles.Count <= 1` on every asset; exactly 1 for the four two-tone roles, exactly 0 for `system` and both solid roles. **Measures:** the number of chromatic roles in one icon. **Basis:** the owner's "multicolour rainbow effect" complaint; R4 shipped 34 pairs with two chromatic inks.

`R4 - pixel proof (unchanged from R4.1.4's R3).` The segment test at [`check-ribbon-glyphs.ps1:254`](../scripts/check-ribbon-glyphs.ps1:254) proves every non-transparent pixel lies on the declared primary-to-accent segment within the premultiplied tolerance. For the two solids `primaryHex == accentHex`, the segment length is zero, and the existing `$segment -eq 0` branch ([`check-ribbon-glyphs.ps1:292`](../scripts/check-ribbon-glyphs.ps1:292)) already handles that path - the same branch every shipped `neutral` asset uses.

#### R5.3.1 The measured demonstration

| Accent | Palette | Role name | Hex | Y | CR vs ribbon | L* | delta L* vs mass | S | R1 (2.9) | R2 (15) |
|---|---|---|---|---|---|---|---|---|---|---|
| Blue | light | `kroll-blue` | `#14487F` | 0.0631 | **8.30** | 30.2 | 18.4 | 0.84 | pass, +5.40 | pass, +3.4 |
| Blue | dark | `sky-blue` | `#4C9FC8` | 0.3050 | **4.27** | 62.1 | 33.4 | 0.62 | pass, +1.37 | pass, +18.4 |
| Green | light | `forest-green` | `#215732` | 0.0737 | **7.59** | 32.6 | 20.8 | 0.62 | pass, +4.69 | pass, +5.8 |
| Green | dark | `forest-green-lift` | `#46B56A` | 0.3539 | **4.86** | 66.0 | 29.5 | 0.61 | pass, +1.96 | pass, +14.5 |
| Red | light | `punch` | `#E2665C` | 0.2645 | **2.99** | 58.5 | 46.7 | 0.59 | pass, +0.09 | pass, +31.7 |
| Red | dark | `punch` | `#E2665C` | 0.2645 | **3.78** | 58.5 | 37.0 | 0.59 | pass, +0.88 | pass, +22.0 |

R3 is demonstrated by construction: every row of R5.4.1 has zero or one accent. The mass rows are R5.1.2.

**Why the accent/mass luminance is not itself a threshold.** The generator only *strokes* glyph items; the sole filled accent is the four `theme-settings` dots ([`gen-ribbon-glyphs.ps1:699`](../scripts/gen-ribbon-glyphs.ps1:699)). Accent items are separate path items drawn on the transparent ribbon, not fills laid over the neutral mass, so the surface an accent edge actually meets is the ribbon - which is what R1 measures. The accent-to-mass L* gap is reported under R2 and passes, but it is not the legibility mechanism.

#### R5.3.2 Why R4's numbers do not carry over

| R4 statement | R5 status |
|---|---|
| Accent floor 2.4 | Superseded: 2.9. The weakest accent rises from 2.49 to 2.99, so the R4 sub-3:1 waiver no longer applies to green. |
| Accent vocabulary `{kroll-green, neutral-light, neutral-dark}` | Superseded: `{kroll-blue, sky-blue, forest-green, forest-green-lift, punch}`. |
| Hue separation >= 40 deg | Retained but dormant; the neutral branch of the same rule is the binding half. |
| "The accent is a smaller area, so a lower floor is safe" | Rejected. The accent's item share ranges from 1 in 4 (`critical-span`, `critical-milestone`) to 8 in 11 (`splitter`), with `theme-settings` at 4 in 5, so area is not a usable proxy. The accent is *smaller in hue count* (one, not two), not reliably smaller in area; hence the floor rises. |

### R5.4 The per-icon assignment

#### R5.4.1 Complete table, all 47 slugs

Tokens: `N` = neutral (`#1F1F1F` on light, `#F2F2F2` on dark); `B` = blue (`#14487F` on light, `#4C9FC8` on dark); `G` = green (`#215732` on light, `#46B56A` on dark); `R` = `#E2665C` on both; `-` = no ink in that slot. A token in the light column resolves to its light hex and in the dark column to its dark hex. `P / A` is primary / accent.

| Slug | Sizes | Role | Light P / A | Dark P / A | Ink |
|---|---|---|---|---|---|
| `add-activity` | 16, 32 | general | N / B | N / B | TwoTone |
| `add-milestone` | 16, 32 | general | N / B | N / B | TwoTone |
| `calendar` | 16 | system | N / - | N / - | Single |
| `cell-lock-closed` | 16 | system | N / - | N / - | Single |
| `cell-lock-open` | 16 | system | N / - | N / - | Single |
| `chart-lock-closed` | 16 | system | N / - | N / - | Single |
| `chart-lock-open` | 16 | system | N / - | N / - | Single |
| `chart-title` | 16 | general | N / B | N / B | TwoTone |
| `circle-dashed` | 16, 32 | general | N / B | N / B | TwoTone |
| `collapse-all` | 16 | system | N / - | N / - | Single |
| `column-hidden` | 16 | system | N / - | N / - | Single |
| `column-visible` | 16 | system | N / - | N / - | Single |
| `copy-editable` | 32 | general | N / B | N / B | TwoTone |
| `critical-milestone` | 16, 32 | critical | N / R | N / R | TwoTone |
| `critical-span` | 16, 32 | critical | N / R | N / R | TwoTone |
| `delineator` | 16, 32 | general | N / B | N / B | TwoTone |
| `demote` | 16 | system | N / - | N / - | Single |
| `diagnostics` | 16 | general | N / B | N / B | TwoTone |
| `duplicate-chart` | 32 | general | N / B | N / B | TwoTone |
| `duration-mode` | 32 | general | N / B | N / B | TwoTone |
| `expand-all` | 16 | system | N / - | N / - | Single |
| `export-png` | 32 | general | N / B | N / B | TwoTone |
| `initialise-sheet` | 32 | general | N / B | N / B | TwoTone |
| `move-down` | 16 | system | N / - | N / - | Single |
| `move-up` | 16 | system | N / - | N / - | Single |
| `open-log` | 16 | general | N / B | N / B | TwoTone |
| `page-landscape` | 32 | general | N / B | N / B | TwoTone |
| `page-portrait` | 32 | general | N / B | N / B | TwoTone |
| `paste` | 32 | general | N / B | N / B | TwoTone |
| `procurement` | 16, 32 | general | N / B | N / B | TwoTone |
| `promote` | 16 | system | N / - | N / - | Single |
| `refresh-chart` | 32 | solid-affirmative | G / - | G / - | **Single, SOLID** |
| `remove` | 32 | solid-destructive | R / - | R / - | **Single, SOLID** |
| `repair` | 32 | general | N / B | N / B | TwoTone |
| `scan` | 32 | general | N / B | N / B | TwoTone |
| `scaling` | 32 | general | N / B | N / B | TwoTone |
| `send-to-powerpoint` | 32 | general | N / B | N / B | TwoTone |
| `show-columns` | 32 | general | N / B | N / B | TwoTone |
| `slide-16x9` | 32 | general | N / B | N / B | TwoTone |
| `slide-4x3` | 32 | general | N / B | N / B | TwoTone |
| `spacer` | 16, 32 | general | N / B | N / B | TwoTone |
| `span-delay` | 16, 32 | general | N / B | N / B | TwoTone |
| `splitter` | 16, 32 | general | N / B | N / B | TwoTone |
| `theme-settings` | 32 | general | N / B | N / B | TwoTone |
| `undo` | 32 | general | N / B | N / B | TwoTone |
| `validate` | 16 | affirmative | N / G | N / G | TwoTone |
| `warnings` | 16 | system | N / - | N / - | Single |

Count check: 28 `general` slugs (36 pairs) + 1 `affirmative` slug (1 pair) + 1 `solid-affirmative` slug (1 pair) + 2 `critical` slugs (4 pairs) + 1 `solid-destructive` slug (1 pair) + 14 `system` slugs (14 pairs) = **47 slugs, 57 pairs, 114 assets**. Two-tone pairs: 36 + 1 + 4 = **41**. Single pairs: 1 + 1 + 14 = **16**.

#### R5.4.2 The two solid icons

"Solid" means one ink for the whole glyph at the existing 2 px stroke; it does not mean a filled shape, and no geometry changes.

| Slug | Light | Dark | Geometry items | Accent roles |
|---|---|---|---|---|
| `refresh-chart` | `#215732` on all four items | `#46B56A` on all four items | 4 (two arcs, two arrowheads) | 0 |
| `remove` | `#E2665C` on all five items | `#E2665C` on all five items | 5 (bin body, lid, handle, two ribs) | 0 |

`refresh-chart` was `kroll-green-lime` with accent items `(2, 4)`; `remove` was `semantic-red` with accent items `(4, 5)`. Both accent lists become empty, which is the whole diff for these two slugs. They are the only assets in the system allowed to have a chromatic primary, and they are held by an exact-set test of two.

#### R5.4.3 The four Revision 4 Punch exceptions

| R4 key | R4 ink | R5 outcome | Why |
|---|---|---|---|
| `remove\|32` | Punch primary + neutral accent | **Solid red**, `solid-destructive` | The owner's "remove as a red" plus "one solid" now covers it. It stops being an exception and becomes one of the two defined solids. |
| `critical-span\|32`, `critical-span\|16` | Punch primary + neutral accent | Neutral primary + red accent on item `(4)` | Critical meaning is carried by the diagonal, which is the secondary section. Red is a first-class accent now, so the written exception is unnecessary. |
| `critical-milestone\|32`, `critical-milestone\|16` | Punch primary + neutral accent | Neutral primary + red accent on item `(4)` | Same reason as `critical-span`. |
| `send-to-powerpoint\|32` | Punch primary + neutral accent | **Neutral primary + blue accent** | Red is reserved for destructive or critical meaning; a send is neither. R4's reason (Punch as an approximation of PowerPoint red-orange) described a hex compromise that the neutral-first composition removes. The slide geometry identifies PowerPoint. |

Of the four slugs, **three keep red** (`remove`, `critical-span`, `critical-milestone`) and **one leaves red** (`send-to-powerpoint`). The *exception set itself is deleted*: red is one of the three closed accents, so no asset is an exception and `$exceptionKeys` / `Test-ExceptionSet` are removed. This closes Revision 4's six-key exception list the same way R4 closed the one-key exclusion list.

### R5.5 The system-glyph boundary

#### R5.5.1 The list, confirmed

The 14 Revision 4 system slugs are confirmed unchanged, now with a declared category:

| Category | What the category admits | Slugs |
|---|---|---|
| `state` (7) | A control state whose state is carried entirely by geometry | `column-visible`, `column-hidden`, `cell-lock-closed`, `cell-lock-open`, `chart-lock-closed`, `chart-lock-open`, `warnings` |
| `affordance` (7) | A neutral command affordance that Excel or the host already draws single-colour | `promote`, `demote`, `move-up`, `move-down`, `expand-all`, `collapse-all`, `calendar` |

#### R5.5.2 The mechanical membership rule

A slug may be `system` if and only if all five hold:

1. It is on the explicit `$systemSlugs` allowlist, which is compared for **exact equality both ways** (`Test-SystemSet`, mirroring the old `Test-ExceptionSet`) - a missing member and an extra member both fail.
2. It ships at 16 px only.
3. Its `ink` is `Single`, `primaryRole` is `neutral-light` / `neutral-dark`, and `accentRoles` is empty.
4. Its `systemCategory` is one of `{state, affordance}`.
5. Its `reason` is non-empty and names the geometry that carries the meaning.

The closed complement makes drift impossible in either direction:

- Every slug **not** on `$systemSlugs` and **not** on `$solidSlugs` must be `TwoTone` with exactly one accent at *every* size it ships.
- `$solidSlugs` is its own exact two-member allowlist; a 32 px `Single` that is not on it fails.
- Therefore `Single` pairs are exactly `14 + 2 = 16`, and the gate asserts that count as well as the set.

The Revision 4 version of this rule could not hold: today's `$singleOnlySlugs` names only six slugs ([`check-ribbon-glyphs.ps1:97`](../scripts/check-ribbon-glyphs.ps1:97)) and the other eight system slugs were protected only by "every 16 px is Single". R5 inverts that rule (16 px is now TwoTone unless system), so the full 14-slug allowlist becomes load-bearing for the first time.

### R5.6 `repair` re-examined

**Decision: keep the accent and keep the two-item split.**

The re-examination: under neutral-first, is `repair` "neutral like the other tools"? There is no neutral tool class. Every other 32 px face - including `scan`, `initialise-sheet`, `scaling`, `export-png` and every add-entity primary - is neutral + accent under R5. A single-neutral `repair` would be the *only* flat 32 px face, which is precisely the "missed icon" perception the owner reported. The alternative of a single blue stroke is worse: a coloured mass contradicts N1.

Evidence that the split is still required: Lucide's `wrench` is one `d` path ([`gen-ribbon-glyphs.ps1:154`](../scripts/gen-ribbon-glyphs.ps1:154)), and the generator accents whole geometry items ([`gen-ribbon-glyphs.ps1:695`](../scripts/gen-ribbon-glyphs.ps1:695)). A one-item glyph cannot carry an accent. The split at the jaw/handle joint, with the handle as item `(2)`, reproduces the same silhouette under round caps and remains the only geometry change in the revision. Its accent role is `kroll-blue` / `sky-blue`, item `(2)`, like every other general face.

### R5.7 The active-style indicator, confirmed

Revision 4's design stands **unchanged**; R5 adds nothing to it and removes nothing. The normative tables are R4.3.2-R4.3.4 and are not restated in full here. The confirmation of record:

- The 20 `styN` rows are `toggleButton` with `getPressed="GetCustomStyleRowPressed"`, `getLabel`, `getVisible`, `getEnabled` and `onAction="OnCustomStyleRowPick"`.
- `GetCustomStyleRowPressed` reuses `GetCustomStyleSelectedIndex` ([`RibbonDropdownProjection.cs:171`](../src/GanttCreator.AddIn/RibbonDropdownProjection.cs:171)) and nothing else; it is gated by `IsCustomStyleMenuAvailable()`.
- All rows unpressed when the selection is not exactly one eligible style-bearing row.
- `None` (`sty1`) pressed for a blank `StyleKey`, a built-in preset, or a deleted/renamed key; the projection maps all three to index 0.
- Nothing pressed when the active style is the 20th user style or later (index beyond the visible bank).
- `onAction` ignores the toggle's `pressed` argument and still assigns.

**Contract delta, confirmed unchanged from R4.3.5:**

| Contract | Today | After | Status |
|---|---|---|---|
| Command ids | 99 | 99 | confirmed at [`RibbonLayoutContractTests.cs:434`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:434) |
| Gate-map entries | 112 | 112 | confirmed by the count pin at [`RibbonLayoutContractTests.cs:437`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:437) |
| Splits | 13 | 13 | confirmed at the same pin |
| `onAction` names / `onChange` / groups / galleries | 46 / 2 / 8 / 0 | 46 / 2 / 8 / 0 | carried from R4.3.5; R5 touches no RibbonX element, so the delta cannot move |
| New callback | - | `GetCustomStyleRowPressed(IRibbonControl) -> bool` | unchanged from R4 |
| `OnCustomStyleRowPick` arity | `(IRibbonControl)` | `(IRibbonControl, bool)` | unchanged from R4 |

No C# file changes for the indicator under R5, and no C# file changes for the colour work: the generated [`RibbonGlyphCatalog.g.cs`](../src/GanttCreator.AddIn/RibbonGlyphCatalog.g.cs:1) carries only control -> slug/size, and no control or size moves.

### R5.8 Gate enforcement

#### R5.8.1 Manifest v3 schema

`version` becomes `3`. Each of the 114 assets carries:

```json
{
  "slug": "initialise-sheet",
  "size": 32,
  "palette": "light",
  "role": "general",
  "ink": "TwoTone",
  "primaryRole": "neutral-light",
  "accentRoles": ["kroll-blue"],
  "primaryHex": "#1F1F1F",
  "accentHexes": ["#14487F"],
  "systemCategory": null,
  "reason": "",
  "sha256": "..."
}
```

`accentRole` (singular) becomes `accentRoles` (array) so "more than one accent" is representable and therefore refusable. `exception` and `excluded` are removed; `systemCategory` is present only on the 14 system assets.

#### R5.8.2 The rules, and the failure they produce

| Refusal | Function | Message on a hypothetical new `send-to-word\|32` |
|---|---|---|
| No role | generator `$inkProblems` | `Ink entry send-to-word\|32 declares no role` |
| Missing ink entry | generator `$inkProblems` | `Ink table does not match the asset table: send-to-word\|32 has no ink entry` |
| General with no accent | generator + gate `Test-DeclaredRole` | `send-to-word-light-32: general asset carries no accent` |
| More than one accent | gate `Test-SingleAccent` | `send-to-word-light-32: asset carries 2 accent roles (max 1)` |
| Accent outside the closed set | gate `Test-AccentRole` | `send-to-word-light-32: accent 'lime-green' is not in the closed accent set {kroll-blue, sky-blue, forest-green, forest-green-lift, punch}` |
| Neutral outside the ramp | gate `Test-NeutralRamp` | `send-to-word-light-32: primary 'kroll-blue' is not in the neutral ramp {neutral-light, neutral-dark}` |
| System slug not on the allowlist | gate `Test-SystemSet` | `system set is [... send-to-word ...], expected [14 slugs]` |
| Solid slug not on the allowlist | gate `Test-SolidSet` | `solid set is [... send-to-word ...], expected [refresh-chart, remove]` |

The new-asset path is therefore fail-closed at three points: the generator will not draw an asset without an ink entry; the generator will not draw an entry without a role; the gate will not pass a manifest whose role, accent count, accent membership, primary role, or allowlist membership is wrong. `verify-quick.ps1` runs the gate, so an unclassified icon cannot be committed. The "missed icon" class is prevented by construction, not by an audit table: an asset either declares a role that passes, or it fails the build.

Gate implementation deltas, against the shipped file:

| Site | Delta |
|---|---|
| [`$manifestVersion:72`](../scripts/check-ribbon-glyphs.ps1:72) | 1 -> **3** |
| [`$approvedRoles:78`](../scripts/check-ribbon-glyphs.ps1:78) | delete `kroll-green`, `lime-green`; add `forest-green` `#215732`, `forest-green-lift` `#46B56A` (7 roles) |
| `$approvedTwoTonePairs:90` | replaced by the `role -> pair` map (`general -> neutral-blue`, `affirmative -> neutral-green`, `critical -> neutral-red`, `system -> neutral`, `solid-affirmative -> solid-green`, `solid-destructive -> solid-red`) |
| [`$exceptionKeys:91`](../scripts/check-ribbon-glyphs.ps1:91), `Test-ExceptionSet:222` | **deleted**; no asset is an exception |
| `$excludedKeys:96`, `Test-ExcludedSet:238` | **deleted** (R4 already planned this; R5 confirms) |
| [`$singleOnlySlugs:97`](../scripts/check-ribbon-glyphs.ps1:97) | becomes `$systemSlugs` (14) + `$systemCategories`; add `$solidSlugs` (2); both exact-set tested |
| [`Test-DeclaredInk:142`](../scripts/check-ribbon-glyphs.ps1:142) | role-driven rewrite; the 16 px Single rule inverts to "TwoTone unless system"; the 32 px Single path becomes "must be a solid"; the Punch-without-exception check is deleted |
| New `Test-DeclaredRole`, `Test-AccentRole`, `Test-NeutralRamp`, `Test-SingleAccent`, `Test-AccentContrast`, `Test-SystemSet`, `Test-SolidSet` | R0-R3 and the two allowlists |
| [`$requiredFields:705`](../scripts/check-ribbon-glyphs.ps1:705) | drop `pair`, `primaryRole` singular, `accentRole`, `exception`, `excluded`; add `role`, `primaryRole`, `accentRoles`, `accentHexes`, `systemCategory` |
| Self-tests ([:512](../scripts/check-ribbon-glyphs.ps1:512)) | add: no role fails; general with no accent fails; two accents fail; `lime-green` accent fails R0; `kroll-blue` primary fails R0; a `sky-blue` light accent fails R1 (2.65); a 15th system slug fails the exact set; a third solid slug fails the exact set; `remove` declared two-tone fails; `refresh-chart` declared neutral fails |
| Output line ([:821](../scripts/check-ribbon-glyphs.ps1:821)) | unchanged: `OK: 44 control(s) and 114 glyph asset(s) ...` |
| `check-ribbon-icons.ps1`, `RibbonGlyphCatalog.g.cs` | byte-identical; no control, size or slug moves |

Generator deltas:

| Site | Delta |
|---|---|
| [`$inkRoles:92`](../scripts/gen-ribbon-glyphs.ps1:92) | 7 roles: keep the two neutrals, `kroll-blue`, `sky-blue`, `punch`; add `forest-green`, `forest-green-lift`; delete `kroll-green`, `lime-green` |
| [`$pairings:107`](../scripts/gen-ribbon-glyphs.ps1:107) | 6 pairs: `neutral`, `neutral-blue`, `neutral-green`, `neutral-red`, `solid-green`, `solid-red`; delete `kroll-blue-sky-blue`, `kroll-green-lime`, `semantic-red` |
| [`$ink:523`](../scripts/gen-ribbon-glyphs.ps1:523) | each of the 57 entries gains `Role`; pair reassigned per R5.4.1; accent index lists are **unchanged** for all 41 two-tone pairs except the three new-at-16 lists R4 already specified (`validate` `(4,5)`, `chart-title` `(2)`, `diagnostics` `(2)`, `open-log` `(4,5)`, `critical-span\|16` `(4)`, `critical-milestone\|16` `(4)`); `refresh-chart` and `remove` become `@()`; `repair\|32` becomes `(2)` with the split |
| [`$inkProblems:742`](../scripts/gen-ribbon-glyphs.ps1:742) | fail on a missing/unknown role, a role/accent-count mismatch, a non-system non-solid entry with no accent, or a solid entry with an accent |
| Manifest emit ([:792](../scripts/gen-ribbon-glyphs.ps1:792), [:864](../scripts/gen-ribbon-glyphs.ps1:864)) | `version: 3`; `role`; `accentRoles` / `accentHexes`; `systemCategory`; drop `exception` and `excluded` |

### R5.9 Impact

| Measure | Shipped v1 | R5 target |
|---|---|---|
| Manifest entries | 114 | 114 |
| Manifest version | 1 | 3 |
| Slugs / pairs | 47 / 57 | 47 / 57 |
| 32 px pairs / 16 px pairs | 29 / 28 | 29 / 28 |
| Two-tone pairs | 28 | **41** |
| Single pairs | 29 | **16** (14 neutral + 2 solid) |
| Pairs with two chromatic inks | 28 | **0** |
| PNG files changed | - | **86** |
| PNG files byte-identical | - | **28** (the 14 system slugs x 2 palettes) |
| New or deleted PNGs | - | 0 |
| `-Verify` before regeneration | `verify: 114/114` | fails with `verify: 86 asset(s) are not byte-identical` |
| `-Verify` after the regeneration commit | - | `verify: 114/114 byte-identical` |

Determinism holds: the write order and manifest order are still the ordinal sort of `slug|size` ([:766](../scripts/gen-ribbon-glyphs.ps1:766)); the only geometry edit is the literal `repair` split; no dependency, font, clock, culture or random value enters the render. The 28 byte-identical files are the proof that the neutral pair and the single-stroke path were not perturbed; the 86 changes are proof that every product face was touched.

### R5.10 Supersession register

| Revision 4 statement | Location | R5 outcome |
|---|---|---|
| Pair set `blue-green` / `green-neutral` / `punch-neutral`; seven roles including `kroll-green` / `lime-green` | R4.1.3 | **Superseded** by R5.2.1. Six pairs, seven roles, no Kroll Green or Lime. |
| R0 accent vocabulary `{kroll-green, neutral-light, neutral-dark}` | R4.1.4 | **Superseded** by R5.3 R0. |
| R1 floor 2.4 | R4.1.4 | **Superseded**: 2.9, and it now applies to every ink, not only the accent. |
| R2 hue >= 40 deg or L* >= 15 | R4.1.4 | **Partially superseded**: the L* branch is kept unchanged and is the binding half; the hue branch is dormant because the primary is achromatic. |
| "The families measure..." table | R4.1.6 | **Superseded** by R5.3.1. |
| "All four Punch exceptions stay... none becomes unnecessary" | R4.1.7 | **Superseded**: `send-to-powerpoint` leaves red; `remove` becomes solid; the exception set is deleted. |
| "Every non-system asset must declare at least one accent" | R4.2.1 | **Superseded**: every non-system, non-solid asset. |
| "Each must be 16 px, Single, neutral" (14-slug allowlist) | R4.2.1 | **Carried**, with `systemCategory` added; the complement now includes the two solids. |
| Colour table 26 / 3 / 4 / 14 | R4.2.2 | **Superseded** by R5.4.1: 28 / 1 / 1 / 2 / 1 / 14. |
| `repair\|32` gains an accent "because every family has one" | R4.2.4 | **Carried** (accent and split kept) with the reason restated in R5.6. |
| Ledger 43 two-tone / 14 single | R4.2.5 | **Superseded**: 41 / 16. Changed/identical counts are unchanged at 86 / 28. |
| `$inkRoles` "drop lime, keep six" | R4.4.1 | **Superseded**: delete `kroll-green` too, add `forest-green` and its lift. |
| Manifest `version: 2`; six exception keys | R4.4.2 | **Superseded**: `version: 3`; zero exception keys. |
| R4.5 decisions 1-3 | R4.5 | **Superseded** by R5.12.1. |
| Commit 2 message and scope | R4.6 | **Superseded** by R5.12.2. |
| R4.3 indicator, R4.3.5 contract delta, R4.4.3 C# pins | R4.3, R4.4.3 | **Not superseded**; carried unchanged and confirmed in R5.7. |

### R5.11 Where the ruling cannot be satisfied exactly

1. **Forest Green on the dark ribbon.** `#215732` measures **1.49:1** against `#333333` - invisible. The literal instruction "use #215732" is therefore satisfiable only on light. R5 keeps the hue and saturation and lifts V from 0.341 to 0.710, giving `#46B56A` at **4.86:1** on dark. This is not Kroll Green sneaking back: the lift is 139.5 deg, Kroll Green is 123.3 deg.
2. **"One solid green" is one solid green per theme, not one hex.** `refresh-chart` is `#215732` on light and `#46B56A` on dark. A single hex would fail N5 on one of the two ribbons in either direction.
3. **Punch red against WCAG 3:1.** `#E2665C` measures **2.99:1** on the light ribbon, **0.01** below SC 1.4.11's 3:1. R5's floor is 2.9, so it passes the project rule; the 0.01 gap is recorded rather than rounded away. If the owner wants 3:1 with no waiver, the light member becomes a 4% darker red such as `#D95C52` (**3.35:1**), which is a new hex and a new D5-level decision.
4. **"Primary colours on the secondary sections" needs two blue members.** `#14487F` measures 8.30 on light but **1.36** on dark, so the dark accent is `#4C9FC8` (4.27). The instruction is met as a hue, not as a single hex.
5. **"Grey" is the black end of the ramp.** `#1F1F1F` is near-black, not mid-grey. It is chosen because it is already measured at 14.74:1 and keeps 28 assets byte-identical. A visibly mid-grey mass is a separate ruling with a full 114-asset regeneration and a lower mass contrast.

### R5.12 Decisions, increment order, exclusions

#### R5.12.1 Decisions required

1. **Ratify the composition change.** Neutral mass, colour on the declared secondary section, at most one chromatic ink per icon. This replaces R4's palette before implementation; R5.10 lists every superseded statement. Recommendation: ratify.
2. **Ratify Forest Green with a same-hue dark lift.** `#215732` on light, `#46B56A` on dark, and no Kroll Green anywhere. Recommendation: ratify; the alternative is a single hex that fails on one theme.
3. **Ratify the three-accent set and `send-to-powerpoint` returning to blue.** Red is destructive/critical only. Recommendation: ratify; this is what removes the last non-semantic red.
4. **Accept Punch at 2.99 on light under the 2.9 floor**, or authorise a darker light red (`#D95C52`, 3.35). Recommendation: accept the measured 0.01 gap; the 2.9 floor still rises from R4's 2.4 and the waiver shrinks from 0.51 to 0.01.
5. **Confirm the indicator is carried unchanged from R4.3.** Recommendation: confirm; R5 adds no RibbonX delta.

#### R5.12.2 Increment order and live gate

| Order | Commit theme | Scope | Why here |
|---|---|---|---|
| 1 | `feat: mark the active custom style in the theme menu` | R4.3 + R4.4.3, unchanged | Contract-only, no assets; review it isolated. |
| 2 | `fix: recolour ribbon glyphs neutral-first with forest green accents` | R5.1-R5.8 | 86 regenerated PNGs, manifest v3, gate rewrite; must be alone with a human visual review. |

**Excluded:** no change to the sizing split, the theme settings button, the page-setup form, or the 16 px expansion; no control, size, group, split, gallery or command id moves; no geometry change except `repair`; no new dependency, Unicode glyph, font, network call or workbook-schema value; no analyzer suppression, `Thread.Sleep`, `Task.Run` around COM, test deletion or threshold loosening.

**Live gate:** light and dark Office themes at 100/150/200 % DPI for the 41 two-tone pairs and the two solids; `refresh-chart` must read as one green and `remove` as one red in both themes; the 14 system assets must be pixel-compared against the shipped files (byte-identical); the owner's eye on `#215732` on light and `#46B56A` on dark before the colour commit is declared done; and the R4.3.4 theme-menu cases (0, 1 and 20 styles; non-style cell; click on the active row). No screenshot is accepted as proof of a RibbonX rule.

## Revision 6 — review closures

**Status:** plan only, 2026-12-09. This revision closes the five blocking findings in [`RIBBON-ICON-AND-FORM-REFINEMENT-REVISION-5-REVIEW.md`](RIBBON-ICON-AND-FORM-REFINEMENT-REVISION-5-REVIEW.md:1). Revisions 1-5 stay intact; R6.7 is the itemised register of every Revision 5 statement this section supersedes. No code, asset, manifest or generated file is changed by this revision.

**Closure map:**

| Finding | Closed in | Closure |
|---|---|---|
| 1. Unsourced ribbon backgrounds | R6.1 | Restated as a declared, enforced surface band plus an Office-version assumption the live gate must confirm. No source is claimed. |
| 2. ADR-0063 D1 forbids accents | R6.2 | A new ADR amends D1. Exact file, decision number, wording and authority named. |
| 3. The 2.9 floor is a waiver | R6.3 | `#E2665C` is retired; the Punch role is `#D95C52`; R1 becomes a genuine 3.0. Every value re-measured. |
| 4. R2 has no implementation | R6.4 | `Test-InkSeparation` specified with helpers, signature, wiring, message and positive tests. The unreachable hue clause is withdrawn. |
| 5. Fourteen empty system reasons | R6.5 | All fourteen authored, plus `Test-SystemReason` with a per-slug geometry token and positive tests. |

**What R6 does not change:** the R5.4.1 slug assignment and its 47 slugs / 57 pairs, every accent index list, the two solid slugs, the neutral ramp, the 14-slug system boundary, the `repair` split, the deterministic write and manifest order, the `-Verify` gate, the control-to-glyph map, and the increment-A contract. Against R5 the only pixel change is the Punch red hex.

### R6.0 Two increments, and what unblocks what

| Order | Commit theme | Scope | State |
|---|---|---|---|
| A | `feat: mark the active custom style in the theme menu` | R4.3 + R4.4.3, confirmed by R5.7; plus the R5.29 work-item file | **Unblocked.** Depends on none of findings 1-5. |
| B | `fix: recolour ribbon glyphs neutral-first with forest green accents and a 3:1 floor` | R5.1-R5.8 as amended by R6, ADR-0083, docs, manifest v3, gate rewrite, 86 PNGs | **Unblocked by R6.1-R6.6.** |

A is indicator-only: no asset, no manifest field, no gate rule, no colour, no ADR. B is the colour commit and stays alone with a human visual review, as R5.12.2 required. ADR-0083 lands immediately before B as its own `docs:` commit, because the repository's source-of-truth order puts an accepted ADR above a roadmap and above shipped code.

#### R6.0.1 Increment A — the indicator, with the house pattern named

The contract is R4.3.1-R4.3.5, unchanged and confirmed by R5.7. The theme menu's twenty `styN` rows change from `button` to `toggleButton` with `getPressed="GetCustomStyleRowPressed"` and `onAction="OnCustomStyleRowPick"`.

**Do not invent a toggle pattern: five `toggleButton` children of a `menu` already ship with `getPressed`.** Copy one of these attribute sets verbatim:

| Control id | Where | Attributes to copy |
|---|---|---|
| `btnDurationCalendar` | [`Ribbon.xml:327`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:327) | `toggleButton` child of `menu`; `getPressed`; two-argument `onAction(IRibbonControl, bool)`; no `getImage`; static `label` |
| `btnDurationWorking` | [`Ribbon.xml:328`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:328) | same |
| `btnToggleAutoRefresh` | [`Ribbon.xml:348`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:348) | `getPressed` plus `getLabel` instead of `label`; no `getImage`; no `size` |
| `btnExportPngTargetClipboard` | [`Ribbon.xml:406`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:406) | `toggleButton` child of `menu`; `getPressed`; no `getImage`; static `label` |
| `btnExportPngTargetFile` | [`Ribbon.xml:407`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:407) | same |

`btnToggleCellLock` ([`Ribbon.xml:356`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:356)) and `btnToggleChartLock` ([:357](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:357)) are `toggleButton` elements but are direct children of a `box` and carry `getImage`; they are not the menu-row pattern. The `styN` rows carry no picture, exactly like the five menu rows above, because a menu row states its own state through the check.

> **Revision 6 correction (2026-12-09, increment A-B review).** Finding 1 of
> [`RIBBON-ICON-AND-FORM-REFINEMENT-INCREMENT-A-B-REVIEW.md`](RIBBON-ICON-AND-FORM-REFINEMENT-INCREMENT-A-B-REVIEW.md:1)
> found that the table above described the five house menu `toggleButton` rows as
> carrying a one-argument `onAction`. All five bind the two-argument
> `(IRibbonControl control, bool pressed)` form; the shipped implementation was
> already correct, step 4 below already required it, and only this table was wrong.

Steps, in order:

1. Create [`docs/work-items/R5.29-ribbon-icon-colour-refinement.md`](../docs/work-items/R5.29-ribbon-icon-colour-refinement.md), naming increments A and B. The repository's first source of truth must exist before the code (review finding 12).
2. Change the twenty `styN` rows in [`Ribbon.xml:182`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:182)-[:201](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:201) to `toggleButton`, adding only `getPressed`.
3. Add `public bool GetCustomStyleRowPressed(IRibbonControl control) -> bool` and its internal static test seam. It returns false unless `IsCustomStyleMenuAvailable()`, parses the `styN` index with the same id parse the row label and visibility callbacks use, and compares it to `GetCustomStyleSelectedIndex` ([`RibbonDropdownProjection.cs:171`](../src/GanttCreator.AddIn/RibbonDropdownProjection.cs:171)). No second projection.
4. Change `OnCustomStyleRowPick` ([`GanttRibbon.Callbacks.cs:1520`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1520)) from one argument to `(IRibbonControl control, bool pressed)`, both the public and internal static overloads; the argument is ignored and the assignment still runs.
5. Tests: the callback-signature rule already resolves by element name, so `toggleButton` `onAction` is pinned as two-argument ([`RibbonCallbackSignatureTests.cs:73`](../tests/GanttCreator.AddIn.Tests/RibbonCallbackSignatureTests.cs:73)) and `getPressed` as `IRibbonControl -> bool` ([:52](../tests/GanttCreator.AddIn.Tests/RibbonCallbackSignatureTests.cs:52)); add the pressed-state cases (one eligible row, blank key, built-in preset, deleted key, index past the twenty-row bank, menu unavailable); keep the contract counts.

**Contract delta, re-confirmed against the shipped ribbon:**

| Contract | Today | After | Evidence |
|---|---|---|---|
| Command ids | 99 | 99 | [`RibbonLayoutContractTests.cs:342`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:342) |
| Gate-map entries | 112 | 112 | the count pin at [:437](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:437) |
| Splits | 13 | 13 | [:591](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:591) |
| `onAction` names / `onChange` / groups / galleries | 46 / 2 / 8 / 0 | unchanged | element-agnostic queries; `CommandElements` includes `toggleButton` ([:320](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:320)) |
| Element counts | 85 `button`, 7 `toggleButton` | 65 `button`, 27 `toggleButton` | twenty rows change element, no id moves |
| New callback | - | `GetCustomStyleRowPressed(IRibbonControl) -> bool` | R4.3.2 |
| `OnCustomStyleRowPick` arity | `(IRibbonControl)` | `(IRibbonControl, bool)` | R4.3.5; ignore `pressed` |

R5.7's sentence "No C# file changes for the indicator under R5" is **superseded**: the new callback and the arity change are C# changes. R5.7's contract table is the authority, not that sentence.

Increment A depends on none of findings 1-5: it touches no glyph asset, no manifest, no gate rule, no colour and no ADR.

#### R6.0.2 Increment B — the colour commit, now unblocked

B ships, in this order: ADR-0083 and its index rows (a `docs:` commit); the manifest v3 / generator / gate changes with the fourteen reasons; the 86 regenerated PNGs and the manifest; the `docs/02-ARCHITECTURE.md` paragraph replacement; `docs/STATUS.md`. The `fix:` commit remains alone for the human visual review. Its scope is R5.1-R5.8 as amended by R6.1, R6.3, R6.4, R6.5 and R6.6; no R5.4.1 assignment, accent index list, control, size or geometry moves.

### R6.1 Finding 1 — the ribbon surface is a declared band, not a guessed hex

**Closure chosen: restate the requirement; claim no source.** This revision has no primary source it can cite for the ribbon command surface per Office theme, so it asserts none. ADR-0063 records neither the two hexes nor any contrast value, so R5.1.1's "the values ADR-0063 already measured" is **withdrawn**: it attributed to the ADR a number the ADR does not contain. The generator comment at [`gen-ribbon-glyphs.ps1:90`](../scripts/gen-ribbon-glyphs.ps1:90)-[:91](../scripts/gen-ribbon-glyphs.ps1:91) repeats that attribution and is corrected in increment B.

The premise becomes shipped data rather than a constant in a script. The manifest gains a top-level floor and a band per palette:

```json
{
  "version": 3,
  "channelTolerance": 12,
  "contrastFloor": 3.0,
  "surfaceBands": {
    "light": ["#FFFFFF", "#F3F2F1"],
    "dark": ["#333333", "#000000"]
  }
}
```

**What the gate claims:** R1 evaluates every declared ink, per asset, against both endpoints of **that asset's own palette band**, and requires the minimum to clear `contrastFloor`. It claims nothing about a surface outside the band. **What it assumes:** `#F3F2F1` is the darkest light command surface and `#333333` the lightest dark command surface across the five themes in scope (Colorful, White, Light Gray, Dark Gray, Black), on the Office builds the live gate names. That is an Office-version assumption, labelled as one, not a measured fact.

Today's numbers do not move: the two R5 hexes are already the worst-case endpoints, so every measurement in R6.3 is still taken against `#F3F2F1` or `#333333`. What changes is the failure behaviour if the assumption is wrong:

- **Live gate must record the premise.** For each of the five themes, at the Office build under test, sample the ribbon command surface and record theme, build, sampled element, method and hex in the R5.29 work item. A screenshot alone is not a sample record.
- **A surface outside the band blocks the commit.** If a light surface samples darker than `#F3F2F1`, or a dark surface lighter than `#333333`, the band endpoint moves to that hex, the gate is re-run, and any ink that now fails is corrected before the commit is declared done.
- **The red's numeric break point is named.** `#D95C52` clears 3.0 at any light surface at or above approx. `#E6E6E6` (sRGB 230): at `#E6E6E6` it measures 3.00. A darker sampled surface requires a darker red and therefore an amendment of ADR-0083's hex, never a lower floor.

This is not a weaker claim than R5's: a single guessed value has become a declared interval, a manifest-visible premise, a human confirmation step, and a stated point at which the red stops working. The gate cannot silently acquire a new background because a band change is a reviewed manifest diff.

### R6.2 Finding 2 — amendment path for ADR-0063 D1

**Path: a new ADR, not an in-place rewrite.** The repository's convention for reversing a decision is a new record: ADR-0041 amends ADR-0040 D2, ADR-0042 amends ADR-0008 D3, and ADR-0082 supersedes D-R7.4. ADR-0011 shows the inline `Amendment —` form used for a narrowing, not for a reversal. This change reverses D1, so it takes a new ADR.

| Item | Value |
|---|---|
| New file | [`docs/adr/0083-ribbon-glyph-accent-and-contrast-policy.md`](../docs/adr/0083-ribbon-glyph-accent-and-contrast-policy.md) |
| Amends | ADR-0063, decision **D1** only |
| Work item | R5.29 |
| Date / status | 2026-12-09, Accepted (owner ruling 2026-12-09, quoted in R5) |
| Index | a new row in [`docs/DECISIONS.md`](../docs/DECISIONS.md:1), and the ADR-0063 row annotated `Accepted (D1 amended 2026-12-09 by ADR-0083)` |
| ADR-0063 body | one `- **Amendment — 2026-12-09 (D1)**:` bullet pointing at ADR-0083; D2-D7 untouched |

**The new D1 wording, verbatim, replacing ADR-0063 D1's sentence "Neutral values only, no accent colour, so a glyph never competes with an Office accent or a chart token":**

> **D1 — Two palettes, two sizes, one geometry, one declared accent.** Every glyph is Lucide geometry on its native 24 × 24 view box, stroke width 2, round caps and joins, rasterised at 16 px and 32 px in a `light` and a `dark` palette. A glyph's primary mass is neutral: `#1F1F1F` on light and `#F2F2F2` on dark. At most one declared accent may be chromatic, drawn only on declared secondary geometry items, chosen from the closed set `{kroll-blue #14487F, sky-blue #4C9FC8, forest-green #215732, forest-green-lift #46B56A, punch #D95C52}` and matching the palette. The 14 system glyphs carry no accent; `refresh-chart` and `remove` are the only two solid-chromatic glyphs. Basis and authority: the owner ruling of 2026-12-09 recorded in R5 — "grey or dark grey/black for the general primary sections ... primary colours on the secondary sections ... refresh as one solid green, remove as a red". ADR-0063 D2-D7 stand unchanged.

ADR-0083 also records the two premises this revision makes explicit: **D2** the 3.0 contrast floor against the declared surface band (R6.1), and **D3** the neutral system set and the two-solid allowlist (R5.5, R5.4.2). Its consequences state the 86 changed / 28 byte-identical asset outcome and that the chart palette is untouched (ADR-0063 D7).

Increment B cannot merge without this file: the accent set would otherwise contradict the ADR that outranks the plan.

### R6.3 Finding 3 — `#D95C52` and a genuine 3.0 floor

R1 becomes `CR >= 3.0` (WCAG 2.1 SC 1.4.11, non-text contrast), evaluated per asset against the band endpoints in R6.1 and taking the minimum. The 2.9 construction is **deleted, not re-parameterised**: a floor defined as "just below the weakest value I want to admit" is a waiver.

The Punch role is `#D95C52` on **both** palettes. `#E2665C` is retired from `$inkRoles`, `$approvedRoles` and every manifest entry. The new hex is still red (hue approx. 4 degrees); it is a darker red, not a hue change, so the owner's "remove as a red" is satisfied rather than overridden.

**Re-measured against the 3.0 floor** (`Y` and `CR` recomputed with the WCAG formula; the surface column is the worst endpoint of the asset's own band):

| Palette | Role | Hex | Worst surface | CR | Margin over 3.0 |
|---|---|---|---|---|---|
| light | `neutral-light` | `#1F1F1F` | `#F3F2F1` | 14.74 | +11.74 |
| light | `kroll-blue` | `#14487F` | `#F3F2F1` | 8.30 | +5.30 |
| light | `forest-green` | `#215732` | `#F3F2F1` | 7.59 | +4.59 |
| light | `punch` | `#D95C52` | `#F3F2F1` | **3.35** | **+0.35** |
| dark | `neutral-dark` | `#F2F2F2` | `#333333` | 11.29 | +8.29 |
| dark | `sky-blue` | `#4C9FC8` | `#333333` | 4.27 | +1.27 |
| dark | `forest-green-lift` | `#46B56A` | `#333333` | 4.86 | +1.86 |
| dark | `punch` | `#D95C52` | `#333333` | **3.37** | **+0.37** |

The retirements remove the old waiver's last trace:

| Value | R5 | R6 |
|---|---|---|
| Floor | 2.9 | **3.0** |
| Punch light | `#E2665C` at 2.99 (0.01 below WCAG) | `#D95C52` at 3.35 |
| Punch dark | `#E2665C` at 3.78 | `#D95C52` at 3.37 (still above the floor; do not "restore" the old hex) |
| Weakest ink | 2.99 | 3.35 |
| Smallest margin | 0.087 over a 2.9 floor | 0.35 over a 3.0 floor |

R2 is unaffected in verdict: `#D95C52` measures L* approx. 55.1, so its gap to the light mass is approx. 43.3 and to the dark mass approx. 40.4. The binding R2 pair remains blue on light at 18.4.

Gate self-tests added in the same commit:

- `#E2665C` on `#F3F2F1` **fails** the 3.0 floor (2.987). This is the regression test that the waiver cannot return.
- `#D95C52` on the real bands **passes** both palettes, and a synthetic light endpoint of `#E1E1E1` makes it **fail** at 2.87, proving the band endpoint is load-bearing rather than decorative.
- A light accent `#4C9FC8` still fails (2.65): the existing self-test survives the floor change.

R5.3's R1, R5.3.1's red rows, R5.11.3's Punch paragraph, R5.12.1 decision 4 and the R5.10 floor row are **superseded** by this section.

### R6.4 Finding 4 — R2 gets a real implementation

R2 is retained with one branch and one function, not with a dormant clause:

- **The rule.** If either role is neutral, `|L*(primary) - L*(accent)| >= 15`. R0 guarantees a neutral primary on every two-tone role, so this branch is always the live one. The hue clause (`>= 40 deg` when both are chromatic) is **withdrawn**: under R0 no two-tone asset can have two chromatic roles, so the clause was unreachable and unenforceable. Leaving it "retained but dormant" was the defect the review found.
- **The function.** `Test-InkSeparation` in [`scripts/check-ribbon-glyphs.ps1`](../scripts/check-ribbon-glyphs.ps1:1), placed immediately after the new `Test-AccentContrast`, before `Test-SystemSet`.
- **What it compares.** The CIE 1976 `L*` of the asset's `primaryHex` and each `accentHexes` entry, derived from WCAG relative luminance with the same 0.03928 knee. It reads manifest hexes only; it does not re-open the PNG.
- **Helpers.** `Get-RelativeLuminance` and `ConvertTo-LStar`, added beside `ConvertTo-Rgb` ([:106](../scripts/check-ribbon-glyphs.ps1:106)). No luminance code exists in the shipped gate today, which is why R5 could not claim the rule.
- **Signature and return.** `param([string]$PrimaryRole, [string]$AccentRole, [string]$PrimaryHex, [string]$AccentHex)`; returns `$null` when the gap clears 15, otherwise one message string.
- **How the gate fails.** The per-asset loop calls it after `Test-DeclaredInk`; a non-null result is added to `$failures`, which already drives the single `exit 1` path ([:816](../scripts/check-ribbon-glyphs.ps1:816)). Message: `send-to-word-light-32: ink separation is 9.4 L*, below the 15 L* floor (primary 'neutral-light', accent 'kroll-blue')`.
- **Positive tests in the same commit.** `neutral-light` `#1F1F1F` against accent `#3A3A3A` (L* approx. 24.4, gap approx. 12.6) fails; accent `#4C9FC8` (62.1, gap 50.3) passes; the shipped minimum, `neutral-light` against `kroll-blue` (11.8 / 30.2 = 18.4), passes.

N1's carrier is corrected: the primary mass being neutral is enforced by R0 `Test-NeutralRamp`, not by R2. R2 carries a different statement — the accent is not a tonal twin of the mass — and now enforces it.

### R6.5 Finding 5 — the fourteen system reasons, authored and checked

R5.5.2 rule 5 stays. The data it requires is authored here, and the check it lacked is added. Every reason names the geometry that carries the meaning; the token in the third column is the one `Test-SystemReason` requires.

| Slug | Category | Reason | Required token |
|---|---|---|---|
| `column-visible` | state | The single tick carries the visible state; geometry alone, no colour. | `tick` |
| `column-hidden` | state | The single dash carries the hidden state; the tick's absence, not a colour, is the signal. | `dash` |
| `cell-lock-closed` | state | The closed shackle meets the lock body, so the locked state is read from a closed loop. | `shackle` |
| `cell-lock-open` | state | The open shackle ends short of the body; the visible gap is the unlocked state. | `shackle` |
| `chart-lock-closed` | state | A closed shackle over the body, whose keyhole marks the chart's shapes; the closed loop states locked. | `keyhole` |
| `chart-lock-open` | state | The same body and keyhole with an open shackle; only the gap differs from chart-lock-closed. | `keyhole` |
| `warnings` | state | The triangle with its exclamation stroke and dot states the warning; the mark, not a colour, carries it. | `triangle` |
| `promote` | affordance | Three right-hand bars plus a left chevron: the chevron states the move, the bars the list it moves within. | `chevron` |
| `demote` | affordance | The same three bars with a right chevron; direction alone separates it from promote. | `chevron` |
| `move-up` | affordance | An up chevron on a vertical shaft; the direction is the whole affordance. | `shaft` |
| `move-down` | affordance | A down chevron on the same shaft; the mirror of move-up and nothing else. | `shaft` |
| `expand-all` | affordance | Two outward chevrons on one axis: top up, bottom down, the list opening. | `chevron` |
| `collapse-all` | affordance | Two inward chevrons on the same axis, pointing at each other, the list closing. | `chevron` |
| `calendar` | affordance | Two binding posts over a rounded frame with one header rule: the date-picker face. | `frame` |

`Test-SystemReason` in the gate:

- Runs only when `role -eq 'system'`; a non-system asset may keep an empty `reason`.
- Requires the trimmed reason to be at least 20 characters and to contain the slug's token from a new `$systemReasonTokens` map (fourteen entries, case-insensitive). A missing or unknown slug in the map fails, so a fifteenth system slug cannot arrive without a reason rule.
- Returns `column-visible-light-16: system reason is empty` or `... system reason does not name its geometry ('tick')`; both go to `$failures`.
- Positive self-tests: an empty reason fails; a reason missing its token fails; all fourteen authored reasons pass (this pins the table above); a non-system asset with an empty reason passes.

The generator writes the same reason into both palettes' entries for each of the fourteen slugs (28 assets), in the `$ink` table's `Reason` field. No new generator throw is added: the generator emits, the gate refuses, and the gate runs in `verify-quick.ps1` on every commit. R5.8's refusal table gains one row: `system reason missing or unnamed | gate Test-SystemReason`.

### R6.6 Revised manifest v3 and gate deltas

The v3 top level is the object in R6.1. Each asset carries this shape (a system asset shown; a non-system asset carries `"systemCategory": null` and may carry an empty `reason`):

```json
{
  "slug": "column-visible",
  "size": 16,
  "palette": "light",
  "role": "system",
  "ink": "Single",
  "primaryRole": "neutral-light",
  "accentRoles": [],
  "primaryHex": "#1F1F1F",
  "accentHexes": [],
  "systemCategory": "state",
  "reason": "The single tick carries the visible state; geometry alone, no colour.",
  "sha256": "..."
}
```

`$requiredFields` becomes exactly: `slug`, `size`, `palette`, `role`, `ink`, `primaryRole`, `accentRoles`, `primaryHex`, `accentHexes`, `systemCategory`, `reason`, `sha256`. It drops `pair`, singular `accentRole`, `exception` and `excluded`; it adds `role`, `accentRoles`, `accentHexes` and `systemCategory`. `systemCategory` is **present on every asset** and `null` outside the system set, which is what the R5 sample already showed.

Corrections carried into this revision because it rewrites the rule that contained them: R3 requires exactly one accent for the **three** two-tone roles (general, affirmative, critical) and zero for `system` and both solids; R1 is per asset against its own palette, never a role-by-background cross-product; the R5.8 delta has **six** new-at-16 accent lists, not three; N4 says exactly **two solid-chromatic-ink** icons.

Gate deltas against the shipped file:

| Site | Delta |
|---|---|
| [`$manifestVersion:72`](../scripts/check-ribbon-glyphs.ps1:72) | 1 -> **3** |
| New `$contrastFloor`, `$surfaceBands`, `$systemReasonTokens`, `$systemSlugs`, `$systemCategories`, `$solidSlugs` | the R6.1 and R6.5 premises; both allowlists exact-set tested |
| [`$approvedRoles:78`](../scripts/check-ribbon-glyphs.ps1:78) | `punch` becomes `#D95C52`; delete `kroll-green`, `lime-green`; add `forest-green`, `forest-green-lift` (7 roles) |
| `$approvedTwoTonePairs:90` | replaced by the role-to-pair map (general/affirmative/critical/system and the two solids) |
| [`$exceptionKeys:91`](../scripts/check-ribbon-glyphs.ps1:91), `Test-ExceptionSet:222` | deleted; no asset is an exception |
| `$excludedKeys:96`, `Test-ExcludedSet:238` | deleted |
| [`$singleOnlySlugs:97`](../scripts/check-ribbon-glyphs.ps1:97) | becomes the 14 `$systemSlugs` plus the two `$solidSlugs` |
| [`Test-DeclaredInk:142`](../scripts/check-ribbon-glyphs.ps1:142) | role-driven rewrite; 16 px is TwoTone unless system; 32 px Single must be a solid; the Punch-without-exception and exclusion checks are deleted |
| New `Test-DeclaredRole`, `Test-AccentRole`, `Test-NeutralRamp`, `Test-SingleAccent`, `Test-AccentContrast`, `Test-InkSeparation`, `Test-SystemReason`, `Test-SystemSet`, `Test-SolidSet` | R0-R3, R6.1, R6.4, R6.5 and the two allowlists |
| [`$requiredFields:705`](../scripts/check-ribbon-glyphs.ps1:705) | the list above |
| Self-tests ([:512](../scripts/check-ribbon-glyphs.ps1:512)) | the R6.3, R6.4 and R6.5 cases, plus: no role fails, general with no accent fails, two accents fail, `lime-green` accent fails, `kroll-blue` primary fails R0, a 15th system slug fails, a third solid fails, `remove` declared two-tone fails, `refresh-chart` declared neutral fails |
| Output line ([:821](../scripts/check-ribbon-glyphs.ps1:821)) | unchanged: `OK: 44 control(s) and 114 glyph asset(s) ...` |

Generator deltas:

| Site | Delta |
|---|---|
| [`$inkRoles:92`](../scripts/gen-ribbon-glyphs.ps1:92) | 7 roles; `punch` `#D95C52`; add `forest-green`, `forest-green-lift`; delete `kroll-green`, `lime-green` |
| [`$pairings:107`](../scripts/gen-ribbon-glyphs.ps1:107) | 6 pairs: `neutral`, `neutral-blue`, `neutral-green`, `neutral-red`, `solid-green`, `solid-red` |
| [`$ink:523`](../scripts/gen-ribbon-glyphs.ps1:523) | a `Role` per entry; the fourteen truths in R6.5; accent index lists unchanged; solids `@()`; `repair\|32` `(2)` with the split |
| [`$inkProblems:742`](../scripts/gen-ribbon-glyphs.ps1:742) | a missing or unknown role, a role/accent-count mismatch, a non-system non-solid entry with no accent, a solid with an accent |
| Manifest emit ([:792](../scripts/gen-ribbon-glyphs.ps1:792), [:864](../scripts/gen-ribbon-glyphs.ps1:864)) | `version: 3`, `contrastFloor`, `surfaceBands`; per asset `role`, `accentRoles`, `accentHexes`, `systemCategory`, `reason`; drop `exception`, `excluded` |
| Comment [:90](../scripts/gen-ribbon-glyphs.ps1:90)-[:91](../scripts/gen-ribbon-glyphs.ps1:91) | replace the unsupported ADR-0063 attribution with the measured values in R6.3 and the band premise in R6.1 |

Docs and governance delta, in increment B: create ADR-0083 and its two index rows; replace the stale paragraph at [`docs/02-ARCHITECTURE.md:324`](../docs/02-ARCHITECTURE.md:324)-[:329](../docs/02-ARCHITECTURE.md:329) ("the 28 approved 32 px pairs a two-tone Kroll ink ... `repair|32` is the one recorded single-colour exclusion") with the R5.29 model: 41 two-tone pairs, one neutral primary plus at most one declared accent; 14 neutral system glyphs; `refresh-chart` and `remove` the only solid-chromatic glyphs; the 3.0 floor against the declared band; ADR-0083 amends ADR-0063 D1. Update `docs/STATUS.md` with the two commit ids.

### R6.7 Supersession register

| Revision 5 statement | Location | R6 outcome |
|---|---|---|
| "They are the values ADR-0063 already measured" | R5.1.1:1244 | **Withdrawn as attribution.** ADR-0063 records no hex and no contrast value. |
| "Ribbon backgrounds are the stated inputs ... light `#F3F2F1`, dark `#333333`" | R5.1.2:1250 | **Superseded** by R6.1: band endpoints and a labelled Office-version assumption, confirmed by the live gate. |
| N1 carried by "gate R0, R2"; N4 "exactly two single-hue icons" | R5.0:1232, :1235 | **Superseded**: N1 is carried by R0 `Test-NeutralRamp`; N4 reads "exactly two solid-chromatic-ink icons". |
| R1 `CR >= 2.9`, basis "0.1 below the weakest accent" | R5.3:1286 | **Superseded** by R6.3: R1 = 3.0 against the band, per asset. |
| R2 hue clause "retained but dormant" | R5.3:1288 | **Superseded** by R6.4: neutral branch enforced by `Test-InkSeparation`; hue clause withdrawn as unreachable under R0. |
| "exactly 1 for the four two-tone roles" | R5.3:1290 | **Superseded**: three two-tone roles. |
| The measured demonstration table, including Punch `#E2665C` 2.99 | R5.3.1:1296 | **Superseded** by the R6.3 table and the `#D95C52` value. |
| "Accent floor 2.4 -> superseded: 2.9" | R5.3.2:1313 | **Superseded**: the live floor is 3.0; the 2.4 to 2.9 step is history. |
| `R` token `#E2665C`; `remove` solid `#E2665C`; the four Punch rows' hex | R5.4.1:1322, R5.4.2:1383, R5.4.3:1391 | **Superseded**: the Punch role is `#D95C52` on both palettes; all four slugs keep their R5 outcome. |
| Rule 5 with no authoring or check | R5.5.2:1417 | **Implemented, not superseded**: R6.5 supplies the reasons and the gate function. |
| "No C# file changes for the indicator under R5" | R5.7:1457 | **Superseded** by R5.7's own contract table: a new `getPressed` callback and a two-argument `onAction` are C# changes. |
| `RibbonLayoutContractTests.cs:434` for 99 ids; "the same pin" for 13 splits | R5.7:1450-1452 | **Corrected** to `:342` and `:591`. |
| Manifest v3 sample with `"reason": ""` and `systemCategory` "only on the 14" | R5.8.1:1465-1482 | **Superseded** by R6.6: `channelTolerance` at the top level, `systemCategory` on every asset, a filled system reason. |
| `$requiredFields` "drop ... `primaryRole` singular" | R5.8:1511 | **Superseded** by R6.6's exact list; `primaryRole` stays, `accentRole` goes. |
| "the three new-at-16 lists" | R5.8:1522 | **Corrected**: six. |
| R4.2.3 "only still-mono glyphs are the 14 system" and R4.2.4 "every 32 px asset is TwoTone" | R4.2.3:1030, R4.2.4 | **Superseded** by the two solids and the two-tone count; the R6.6 docs paragraph records it. |
| R4.4.1's `validate\|16` `(1,2,3)` and `repair\|32` `(2,3)` | R4.4.1 | **Superseded**: `(4,5)` and `(2)` per R5.8; the geometry confirms it (items 4-5 are the ticks; item 2 is the split handle). |
| R5.11.3 Punch paragraph and "the 2.9 floor" | R5.11.3:1570 | **Superseded** by R6.3. |
| Decision 4 "accept Punch at 2.99 under the 2.9 floor" | R5.12.1:1581 | **Superseded**: adopt `#D95C52` under a 3.0 floor. |
| Increment order 1 / 2 with no colour dependency note | R5.12.2:1586 | **Superseded** by R6.0: A indicator-only and independent; B colour, unblocked by R6. |
| `splitter`'s 8-of-11 accent ratio cited without a reason | R5.3.2:1316 | **Closed**: the eight accent items are the short split-mark dashes; the three long rails that carry the silhouette stay neutral, so the dashed runs are the secondary section. |

### R6.8 Exit criteria for increment B

1. ADR-0083 merged, `docs/DECISIONS.md` carries its row and the ADR-0063 annotation, and ADR-0063 carries the amendment bullet.
2. Manifest v3 carries `contrastFloor: 3.0`, both surface bands, the fourteen reasons and the corrected `$requiredFields`; no `exception` or `excluded` key survives.
3. The gate is green with `Test-AccentContrast`, `Test-InkSeparation` and `Test-SystemReason` in place, and every positive self-test in R6.3-R6.5 is present in the same commit.
4. `gen-ribbon-glyphs.ps1 -Verify` prints `verify: 114/114 byte-identical`; 86 PNGs changed, 28 byte-identical (the 14 system slugs in both palettes).
5. The five-theme surface sample is recorded per R6.1, and any endpoint correction has been applied and re-measured.
6. `docs/02-ARCHITECTURE.md` no longer describes the Kroll model; `docs/STATUS.md` records both commit ids.
7. No new dependency, no Unicode glyph, no command removal, no analyzer suppression, no `Thread.Sleep`, no `Task.Run` around COM, no threshold loosening, and no change to the deterministic write order.

**Still open, not closed by this revision:** none of the review's blocking findings. Finding 14's splitter sentence is supplied in R6.7; findings 6-13 and 15-16 are closed where R6 rewrites the statement or schema they live in. No other review item is claimed.

## Revision 7 — grey theme neutral

**Status:** proposed. Awaiting the owner's answer to D-R7.1 and D-R7.2 before implementation. Revisions 1-6 are kept intact; the specific statements this revision replaces are listed in R7.9, and everything not listed there stands.

**Owner feedback (verbatim, 2026-12-09):**

> "The implementation looks good. On the grey theme, white is not the best contrast for it, review an alternative. the black and white theme look good and can stay as it"

**Scope:** one neutral ink, for one Office theme. No accent, geometry, stroke width, size, slug or control moves.

### R7.0 The runtime fact: the themes are distinguishable, and the resolver already knows which is which

**How a light or dark asset is chosen today.** There is no `Application` inspection, no COM call and no `IRibbonUI` invalidation on theme change. The palette is read from the registry and resolved on **every** image request:

| Step | Code | What it does |
|---|---|---|
| 1 | [`GanttRibbon.Callbacks.cs:154`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:154) | The one shared `getImage` callback; forwards the control id. |
| 2 | [`RibbonGlyphAssets.cs:57`](../src/GanttCreator.AddIn/RibbonGlyphAssets.cs:57) | Builds `slug-palette-size.png` from the catalogue entry and `RibbonGlyphEnvironment.Current`. |
| 3 | [`RibbonGlyphEnvironment.cs:49`](../src/GanttCreator.AddIn/RibbonGlyphEnvironment.cs:49) | Resolves the palette per call — no cache. |
| 4 | [`RibbonGlyphEnvironment.cs:60`](../src/GanttCreator.AddIn/RibbonGlyphEnvironment.cs:60) | Reads `HKCU\Software\Microsoft\Office\{16.0,15.0,14.0}\Common\UI Theme`; [`RibbonGlyphEnvironment.cs:78`](../src/GanttCreator.AddIn/RibbonGlyphEnvironment.cs:78) reads `AppsUseLightTheme`. |
| 5 | [`RibbonGlyphTheme.cs:83`](../src/GanttCreator.AddIn/RibbonGlyphTheme.cs:83) | Switches on the observed integer and returns `Light` or `Dark`. |

**The defect is not that the runtime cannot tell grey from black.** It can. `OfficeDarkGray = 3` and `OfficeBlack = 4` are separate `case` labels in the same switch ([`RibbonGlyphTheme.cs:89`](../src/GanttCreator.AddIn/RibbonGlyphTheme.cs:89)), and the integer reaches that switch on every image request. The defect is the line after: both labels fall through to one `return RibbonGlyphPalette.Dark`, because the enum has exactly two members ([`RibbonGlyphTheme.cs:6`](../src/GanttCreator.AddIn/RibbonGlyphTheme.cs:6)) and the asset set has exactly two palettes. **The distinction is observed and then discarded one line later.** Nothing new needs to be read from the host.

**What this revision does not claim.** Whether Excel re-asks `getImage` for every control after an in-session theme switch, without a ribbon reload, is host behaviour. The palette is resolved per call so no cache can go stale, but the re-query itself is an open item for the live gate (R7.7), not a fact asserted here.

### R7.1 Which theme is "grey"

| Owner's word | Office theme | `UI Theme` | Palette today | Neutral today | Surface band |
|---|---|---|---|---|---|
| "grey" | **Dark Gray** | `3` | `Dark` | `#F2F2F2` | `#333333`-`#2B2B2B` (assumed) |
| "black" | **Black** | `4` | `Dark` | `#F2F2F2` | `#000000` |
| "white" | **White** | `5` | `Light` | `#1F1F1F` | `#FFFFFF`-`#F3F2F1` |
| (unmentioned) | Colorful | `7` | `Light` | `#1F1F1F` | light band |
| (unmentioned) | Use system setting | `6` | Windows flag | either | n/a |

The only Office theme named "grey" is **Dark Gray**, so `#F2F2F2` is painted on both Dark Gray and Black today. The owner is complaining about one of the two consumers of that ink, and only one of them can move.

**Ambiguity that must be closed, not assumed away.** ADR-0083 D2 and Revision 6 name a fifth theme, "Light Gray" ([`0083-ribbon-glyph-accent-and-contrast-policy.md:44`](../docs/adr/0083-ribbon-glyph-accent-and-contrast-policy.md:44)), which has **no** `UI Theme` constant in the resolver. On a build that still offers it, the value falls through to the Windows flag ([`RibbonGlyphTheme.cs:97`](../src/GanttCreator.AddIn/RibbonGlyphTheme.cs:97)). If the owner's "grey" is that legacy light-grey theme, the answer inverts: `#1F1F1F` is correct there, and near-white glyphs would mean the resolver fell through to `Dark` on a Windows-dark machine. That is a different defect with a different fix, so it is D-R7.1, the first question to close.

### R7.2 What the grey surface is

**No measured value exists in this repository.** `#333333` is the declared dark band endpoint from Revision 6.1, labelled there and in ADR-0083 D2 as an **Office-version assumption** to be sampled by the live gate. It is not a measurement and this revision does not present it as one.

The new palette needs a band of its own, and the manifest schema requires at least two endpoints ([`check-ribbon-glyphs.ps1:1102`](../scripts/check-ribbon-glyphs.ps1:1102)). Proposed band:

```
darkgray = @('#333333', '#2B2B2B')
```

`#333333` is the assumed ribbon surface (the lightest, therefore the worst case for a light ink). `#2B2B2B` is the darker command surface, and it is the value the add-in already uses for dark chrome ([`PlotDatePickerForm.cs:170`](../src/GanttCreator.AddIn/PlotDatePickerForm.cs:170)); a darker surface can only *raise* a light ink's contrast, so the second endpoint cannot weaken the check.

**Live-gate obligation:** sample Dark Gray's ribbon, group and menu surfaces on the owner's build, record the hexes, and move the endpoint if the sample differs — the ADR-0083 D2 protocol, unchanged.

### R7.3 Why white is the wrong answer, in numbers

| Ink | vs `#333333` grey | vs `#2B2B2B` | vs `#000000` black | vs `#FFFFFF` white | vs `#F3F2F1` |
|---|---|---|---|---|---|
| `#F2F2F2` (current dark) | **11.29** | 12.64 | **18.76** | 1.12 | 1.00 |
| `#D0D0D0` (proposed) | **8.19** | 9.18 | **13.61** | 1.67 | 1.44 |
| `#1F1F1F` (light) | 1.30 | 1.16 | 1.27 | 16.48 | 14.74 |

Three conclusions, and one of them contradicts a lazy reading of the complaint:

1. **11.29 is not a legibility failure.** It is 3.8x the 3.0 floor and 89% of the maximum achievable on that surface (pure white measures 12.63). The gate does not fire, and no threshold is breached.
2. **The owner's claim is therefore about how the glyph reads, not whether it can be read** — and the numbers support it. `#F2F2F2` has relative luminance 0.888 against a surface at 0.033, a 26.8x ratio: the brightest ink physically available on that chrome. At 16 px with 2 px strokes, that is where halation lives.
3. **The real defect is that one ink was tuned for the darkest surface and inherited by a lighter one.** `#F2F2F2` is correct on Black (18.76, surface luminance 0). It was never chosen for a surface at 0.033; it is Black's neutral reused because the enum had no third value.

**Honesty note:** points 1-3 are an inference from the ratios plus the owner's observation. They are not a measurement of his screen, and this revision does not claim the current state is broken — only that it is over-bright for the grey surface, which is what he said.

### R7.4 The replacement neutral

**Proposal: `neutral-mid` `#D0D0D0`**, served only by a new `darkgray` palette.

| Property | `#F2F2F2` | `#D0D0D0` |
|---|---|---|
| Relative luminance | 0.8879 | 0.6307 |
| CIE L* | 95.5 | 83.5 |
| Contrast on grey `#333333` | 11.29 | **8.19** |
| Contrast on `#2B2B2B` | 12.64 | 9.18 |
| Contrast on black `#000000` | 18.76 | **13.61** |
| Contrast on white `#FFFFFF` | 1.12 | **1.67** |
| L* gap to `forest-green-lift` `#46B56A` | 29.5 | 17.4 |

**The value is constrained, not chosen.** The 15 L* ink-separation rule ([`check-ribbon-glyphs.ps1:422`](../scripts/check-ribbon-glyphs.ps1:422)) applies to any asset whose primary or accent is neutral, and `validate` pairs the neutral mass with `forest-green-lift` (L* 66.05) in the dark pair. The neutral must therefore sit at or above **L* 81.05**:

| Candidate | Contrast on grey | L* | Gap to `#46B56A` | Verdict |
|---|---|---|---|---|
| `#C8C8C8` | 7.55 | 80.6 | 14.6 | **fails** the 15 L* floor by 0.4 |
| `#CACACA` | 7.73 | 81.4 | 15.3 | first integer that passes; no margin |
| `#CCCCCC` | 7.87 | 82.0 | 16.0 | passes with 1.0 margin |
| **`#D0D0D0`** | **8.19** | **83.5** | **17.4** | **proposed: 2.4 L* of margin, 2.7x the contrast floor** |
| `#E0E0E0` | 9.57 | 89.2 | 23.1 | gentler step; keeps more of the glare |

`#C8C8C8` is the obvious "30% dimmer" choice and it is the one that fails; that is the evidence the band is narrow. `#D0D0D0` is the lowest round value with real margin on both constraints.

**The 1.67 on white is irrelevant by construction, and must stay that way.** The `darkgray` palette is reachable only through `UI Theme = 3`; the unreadable-key path falls through to the Windows flag, never to `darkgray` ([`RibbonGlyphTheme.cs:97`](../src/GanttCreator.AddIn/RibbonGlyphTheme.cs:97)). A near-invisible-on-white neutral is safe only while that routing stays closed, so R7.7 adds a test that `null` and `6` never resolve to `DarkGray`.

### R7.5 The cost

**114 -> 171 PNGs (+57). Manifest 114 -> 171 entries. No deletions, no modifications.**

- 47 slugs / 57 slug/size pairs x 3 palettes = 171.
- 55 of the 57 new files differ from their `dark` twin. The 2 that do not are the solid slugs (`refresh-chart`, `remove`, both 32 px only): a solid carries no neutral, so its `darkgray` file is byte-identical to its `dark` file.
- No project-file change: [`GanttCreator.AddIn.csproj:79`](../src/GanttCreator.AddIn/GanttCreator.AddIn.csproj:79) embeds `Resources\*.png` by glob.

**Why nothing smaller works.**

| Smaller option | Why it fails |
|---|---|
| Reuse `dark` with a new neutral | Changes Black, which the owner ruled must stay. |
| Serve `light` on Dark Gray | `#1F1F1F` measures **1.30** on `#333333`; below the floor. |
| Partial third set (neutral-bearing pairs only) | Saves exactly **2 files** and adds a missing-asset fallback, contradicting the "null in, null out, no silent fallback" contract ([`RibbonGlyphAssets.cs:22`](../src/GanttCreator.AddIn/RibbonGlyphAssets.cs:22)). Two files are not worth a new failure mode. |
| Runtime tint of the same PNG | `getImage` returns a committed `IPictureDisp`; the host applies no tint. |

A third set is unavoidable because the only thing that differs is the ink, and ink is baked into the file.

### R7.6 What must not move

| Item | Pin |
|---|---|
| White palette, all 57 files | byte-identical; `#1F1F1F` unchanged |
| Black palette, all 57 files | byte-identical, **including `#F2F2F2`** |
| Accent hexes and the one-accent rule | `kroll-blue`, `sky-blue`, `forest-green`, `forest-green-lift`, `punch` unchanged |
| The two solids | `refresh-chart` green, `remove` red; no third solid |
| The 14 system slugs and their reasons | exact-set allowlist, both directions |
| The 3.0 floor | unchanged; no waiver |
| Closed sets | role vocabulary, accent set, palette set (gains exactly one member), system and solid allowlists |
| Geometry | Lucide 24x24 view box, stroke 2, round caps and joins |
| 47 slugs / 57 pairs / every size and accent index | unchanged |
| [`RibbonGlyphCatalog.g.cs`](../src/GanttCreator.AddIn/RibbonGlyphCatalog.g.cs:1) | byte-identical; no control, size or slug moves |
| Deterministic write and manifest order | unchanged |

### R7.7 Gate, manifest and test delta

| File:line | Change | New expected value |
|---|---|---|
| [`gen-ribbon-glyphs.ps1:103`](../scripts/gen-ribbon-glyphs.ps1:103) | `$inkRoles` gains a neutral | `'neutral-mid' = @(0xD0, 0xD0, 0xD0)` |
| [`gen-ribbon-glyphs.ps1:116`](../scripts/gen-ribbon-glyphs.ps1:116) | every one of the six `$pairings` gains a `Grey` member | neutral mass `neutral-mid`; accents as the dark member; solids unchanged |
| [`gen-ribbon-glyphs.ps1:857`](../scripts/gen-ribbon-glyphs.ps1:857) | palette loop | `@('light', 'dark', 'darkgray')`, three-way theme name |
| [`gen-ribbon-glyphs.ps1:944`](../scripts/gen-ribbon-glyphs.ps1:944) | manifest `version` | `3` -> `4` |
| [`gen-ribbon-glyphs.ps1:947`](../scripts/gen-ribbon-glyphs.ps1:947) | `surfaceBands` | gains `darkgray = @('#333333', '#2B2B2B')` |
| [`check-ribbon-glyphs.ps1:73`](../scripts/check-ribbon-glyphs.ps1:73) | `$manifestVersion` | `4` |
| [`check-ribbon-glyphs.ps1:80`](../scripts/check-ribbon-glyphs.ps1:80) | `$surfaceBands` | third band, same two hexes |
| [`check-ribbon-glyphs.ps1:89`](../scripts/check-ribbon-glyphs.ps1:89) | `$approvedRoles` | `'neutral-mid' = '#D0D0D0'` (eight roles) |
| [`check-ribbon-glyphs.ps1:114`](../scripts/check-ribbon-glyphs.ps1:114) | `$neutralRamp` | `darkgray = 'neutral-mid'` |
| [`check-ribbon-glyphs.ps1:119`](../scripts/check-ribbon-glyphs.ps1:119) | `$accentMemberPalettes` | `'both'` cannot express three palettes; becomes a set per role: `sky-blue` and `forest-green-lift` gain `darkgray`, `punch` all three |
| [`check-ribbon-glyphs.ps1:311`](../scripts/check-ribbon-glyphs.ps1:311) | membership test | compares against the set, not the `'both'` sentinel |
| [`check-ribbon-glyphs.ps1:409`](../scripts/check-ribbon-glyphs.ps1:409) | **neutral predicate is hard-coded to two literals** | must be driven by the ramp; otherwise every `darkgray` asset silently skips the 15 L* rule — a hole, not a gap |
| [`check-ribbon-glyphs.ps1:497`](../scripts/check-ribbon-glyphs.ps1:497) | palette closed set | `light`, `dark`, `darkgray` |
| [`check-ribbon-glyphs.ps1:1097`](../scripts/check-ribbon-glyphs.ps1:1097) | band validation loop | three palettes |
| [`check-ribbon-glyphs.ps1:1215`](../scripts/check-ribbon-glyphs.ps1:1215) | derived-set coverage | every control pair has an asset in all three palettes |
| [`check-ribbon-glyphs.ps1:1237`](../scripts/check-ribbon-glyphs.ps1:1237) | output line | `OK: 44 control(s) and 171 glyph asset(s) verified across all palettes, ...` |
| [`check-ribbon-glyphs.ps1:879`](../scripts/check-ribbon-glyphs.ps1:879) | self-tests | add: `darkgray` declaring `neutral-dark` fails; `neutral-mid` on `light` fails; a 14.6 L* gap fails and a 17.4 gap passes; a fourth palette fails |
| [`RibbonGlyphTheme.cs:6`](../src/GanttCreator.AddIn/RibbonGlyphTheme.cs:6) | enum | gains `DarkGray` |
| [`RibbonGlyphTheme.cs:89`](../src/GanttCreator.AddIn/RibbonGlyphTheme.cs:89) | switch | `OfficeDarkGray` -> `DarkGray`; `OfficeBlack` stays `Dark` |
| [`RibbonGlyphAssets.cs:43`](../src/GanttCreator.AddIn/RibbonGlyphAssets.cs:43) | suffix mapping | three-way; `darkgray` -> `darkgray` |
| [`RibbonGlyphThemeTests.cs:10`](../tests/GanttCreator.AddIn.Tests/RibbonGlyphThemeTests.cs:10) | theory | split: `OfficeDarkGray` -> `DarkGray`; `OfficeBlack` -> `Dark` |
| [`RibbonGlyphThemeTests.cs:43`](../tests/GanttCreator.AddIn.Tests/RibbonGlyphThemeTests.cs:43) | new test | `6`, `null` and an unknown value never resolve to `DarkGray` |
| [`RibbonGlyphAssetsTests.cs:22`](../tests/GanttCreator.AddIn.Tests/RibbonGlyphAssetsTests.cs:22) | `_palettes` | gains `DarkGray`; every existence test then covers 171 |
| [`PlotDatePickerForm.cs:170`](../src/GanttCreator.AddIn/PlotDatePickerForm.cs:170) | binary dark check | `Current is Dark or DarkGray` |
| ADR-0083 D1, D2 | amendment | three palettes; third band; `#F2F2F2` remains the Black neutral |
| [`docs/02-ARCHITECTURE.md`](../docs/02-ARCHITECTURE.md:320), `docs/DECISIONS.md`, `docs/STATUS.md` | record | family rule, amendment row, commit ids |
| `gen-ribbon-glyphs.ps1 -Verify` | expected line | `verify: 171/171 byte-identical` |

No test may be deleted or loosened. The count moves from 114 to 171 in exactly the places above and nowhere else.

### R7.8 Owner decisions

| Id | Decision | Why it is a fork |
|---|---|---|
| **D-R7.1** | Is "grey" the Dark Gray theme (`UI Theme = 3`), or the legacy Light Gray theme named in ADR-0083 D2? | If it is Light Gray, the resolver has no value for it and the near-white the owner sees is a fall-through defect, not an ink choice. The whole revision then changes shape. |
| **D-R7.2** | Approve a third neutral, amending R5.1's "the count is two" and ADR-0083 D1's "two palettes". | R5.1 rejected a third grey because it would have "no semantic job". This one has a surface job, not a state job, so the rule is amended for a stated reason rather than quietly broken. |
| **D-R7.3** | The exact hex: `#D0D0D0` (8.19, proposed), `#CCCCCC` (7.87, tighter), `#E0E0E0` (9.57, gentler). | Only the owner can judge the step on his own screen; the gate only proves all three are legal. |
| **D-R7.4** | Accept +57 assets (114 -> 171). | It is the smallest set that changes grey alone; there is no cheaper option that leaves Black untouched. |

### R7.9 Superseded statements

| Statement | Location | R7 outcome |
|---|---|---|
| "The near-white stroke, for the Dark Gray and Black Office themes" | [`RibbonGlyphTheme.cs:11`](../src/GanttCreator.AddIn/RibbonGlyphTheme.cs:11) | **Superseded**: Dark Gray gets `neutral-mid`; near-white becomes Black's alone. |
| "The count is two ... A third or fourth grey would have no semantic job" | R5.1:1246 | **Superseded in part**: the third neutral has a surface job, not a state job. |
| "Two palettes ... `#F2F2F2` on dark" | [`0083-ribbon-glyph-accent-and-contrast-policy.md:28`](../docs/adr/0083-ribbon-glyph-accent-and-contrast-policy.md:28) | **Amended** (D1): three palettes; `#F2F2F2` remains the dark neutral for Black. |
| The two-band `surfaceBands` in D2 and in the manifest | [`0083-ribbon-glyph-accent-and-contrast-policy.md:39`](../docs/adr/0083-ribbon-glyph-accent-and-contrast-policy.md:39), [`gen-ribbon-glyphs.ps1:947`](../scripts/gen-ribbon-glyphs.ps1:947) | **Amended** (D2): a third band. |
| `A_dark_office_theme_resolves_to_the_dark_palette` with `[InlineData(OfficeDarkGray)]` | [`RibbonGlyphThemeTests.cs:10`](../tests/GanttCreator.AddIn.Tests/RibbonGlyphThemeTests.cs:10) | **Superseded**: the two themes no longer share a palette. |
| `bool dark = RibbonGlyphEnvironment.Current == RibbonGlyphPalette.Dark` | [`PlotDatePickerForm.cs:170`](../src/GanttCreator.AddIn/PlotDatePickerForm.cs:170) | **Superseded**: a two-value assumption over a three-value enum. |
| "in both palettes" / "across both palettes" | [`check-ribbon-glyphs.ps1:5`](../scripts/check-ribbon-glyphs.ps1:5), `:1200`, `:1237` | **Superseded**: three palettes, 171 assets. |
| The five-theme list naming Light Gray | [`0083-ribbon-glyph-accent-and-contrast-policy.md:44`](../docs/adr/0083-ribbon-glyph-accent-and-contrast-policy.md:44), R6.1 | **Not superseded, flagged**: Light Gray has no `UI Theme` constant. Open as D-R7.1. |

### R7.10 Exit criteria

1. D-R7.1, D-R7.2 and D-R7.3 answered by the owner; the work item named (extend R5.29 or open R5.30).
2. `gen-ribbon-glyphs.ps1` regenerates 171 assets; the 114 existing files are byte-identical before and after.
3. `gen-ribbon-glyphs.ps1 -Verify` prints `verify: 171/171 byte-identical`.
4. The gate is green with the third palette in every closed set, the neutral predicate no longer hard-coded, and the new positive and negative self-tests in the same commit.
5. `RibbonGlyphThemeTests` proves `3` -> `DarkGray`, `4` -> `Dark`, `5`/`7` -> `Light`, and that `6`/`null`/unknown never reach `DarkGray`.
6. `RibbonGlyphAssetsTests` covers all three palettes and all 171 files.
7. The live gate samples the Dark Gray surfaces, records the hexes, and moves the band endpoint if the sample differs.
8. ADR-0083 amended (D1, D2), `docs/DECISIONS.md` row, `docs/02-ARCHITECTURE.md`, `docs/STATUS.md` updated; no analyzer suppression, no dependency, no threshold loosening.
