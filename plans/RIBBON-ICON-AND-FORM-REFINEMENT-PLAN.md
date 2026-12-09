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
