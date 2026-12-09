# Ribbon icon and form refinement — final review (increments 4–7)

**VERDICT: Approve.**

**SCOPE:** commits `f1848fb` (R5.28 record), `410876e` (whole margin split), `9ab56ae` (theme menu, D3 removal), `ddfa95f` (Page setup form), `9e8b5df` (two-tone ink and manifest), and the files they touch. Plan sections A1, A4, A6, A7, the owner rulings of 2026-12-08, and earlier review findings P2-1 and P2-2. Excluded: increments 1–3 (reviewed separately), the full `verify.ps1` run, `verify-office.ps1`, and every live Excel observation.

**COUNTS:** 0 blocking, 0 high, 1 medium, 6 low.

**TOP RISK:** the style-row bound reads the `None`-inclusive count, so the next change to that projection can hide the last user style while every current test stays green.

**METHOD:** every commit read with `git show`; the asset set re-derived from `scripts/ribbon-glyph-manifest.json` and the Resources folder; `check-ribbon-glyphs.ps1` run (`OK: 44 control(s) and 114 glyph asset(s) ... no orphan`); `gen-ribbon-glyphs.ps1 -Verify` run (`verify: 114/114 byte-identical`); `check-status.ps1` run (`OK (342 hashes, 235 paths, 132 roadmap IDs, 964 work-item evidence lines verified)`); `check-md-links.ps1` run (`OK: all relative markdown links resolve`); the targeted AddIn suite run (222 passed, 0 failed). The working tree was clean before this report was created. `verify.ps1` itself was not run.

## Blocking findings

None. No P0 and no P1 finding survived verification.

## Non-blocking findings

### 1. The style-row bound reads the None-inclusive count (P2)

Where: [`GanttRibbon.Callbacks.cs:1479`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1479) and [`GanttRibbon.Callbacks.cs:1510`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1510).

What happens: rows 2–20 are visible when `HasUserCustomStyles() && index < GetCustomStyleCount()`, and enablement uses the same bound. [`GetCustomStyleCount()`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:1985) is documented as "a leading `None` clear item plus the user-created ... keys ... always at least 1". The expression is therefore `index - 1 < CustomStyleOptions.Count`, not the rule the plan, the work item and the architecture doc say is used: "reads `CustomStyleOptions`, never `GetCustomStyleCount()`" ([`R5.28:128`](R5.28-ribbon-icon-and-form-refinement.md:128), [`02-ARCHITECTURE.md:320`](../docs/02-ARCHITECTURE.md:320)).

Why it matters: today the two forms agree. If the retired `ddnCustomStyle` projection is ever removed and `GetCustomStyleCount` stops adding the leading item, then with one user style `sty2` (index 1) becomes hidden while `GetCustomStyleRowLabel` and `OnCustomStyleRowPick` still index that style as item 1. The user's only style disappears from the menu, and every current test stays green.

Proof: reading, not a run. The tests pass because the `+1` invariant holds today.

Fix: name the user-created count once and use it. Behaviour change: none.

```csharp
internal int GetUserCustomStyleCount() => _state.CustomStyleOptions.Count;

// GetCustomStyleRowVisible, index > 0:
_ => RibbonGetter.Read(stateService, s => index <= s.GetUserCustomStyleCount(), false),

// GetCustomStyleRowEnabled:
s => s.IsCustomStyleMenuAvailable() && index <= s.GetUserCustomStyleCount(),
```

(The alternative is to correct the two documents. Either way, one source of truth.)

### 2. The excluded set is open; only the exception set is exact (P3)

Where: [`check-ribbon-glyphs.ps1:163-173`](../scripts/check-ribbon-glyphs.ps1:163).

What happens: a 32 px `Single` passes when it carries `excluded: true` and any non-empty reason. The exception set is pinned exactly ([`:91`](../scripts/check-ribbon-glyphs.ps1:91) and `Test-ExceptionSet`), but there is no equivalent pin for `excluded`.

Why it matters: the owner approved 28 two-tone pairs plus one recorded exclusion. A future icon can skip the recolour with a plausible sentence, and no gate notices.

Fix: add `$excludedKeys = @('repair|32')`, a `Test-ExcludedSet` mirroring `Test-ExceptionSet`, and a negative self-test with a second excluded pair. Behaviour change: none.

### 3. The work item names a margin fact that does not exist (P3)

Where: [`R5.28:58`](R5.28-ribbon-icon-and-form-refinement.md:58) names `The_margin_gate_is_false_in_custom_size_and_true_for_a_fixed_preset`. No such method exists. The assertions are inside `Custom_mode_disables_the_whole_margin_split_and_keeps_the_size_split_live` at [`GanttRibbonChartTests.cs:571-601`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:571).

Why it matters: the record's acceptance test list does not resolve. A future reader searches for a fact that was never written.

Fix: rename the doc entry to the real fact, or extract the predicate assertions into the named fact. Behaviour change: none.

### 4. The new preset-to-asset fact does not catch a slug swap (P3)

Where: [`RibbonGlyphAssetsTests.cs:348-376`](../tests/GanttCreator.AddIn.Tests/RibbonGlyphAssetsTests.cs:348).

What happens: the fact walks the Size menu rows, maps each row to a preset, asks `SizeGlyphSlug`, and asserts the returned slug has both palettes at 32 px. If A4 portrait returned `slide-16x9` and A4 landscape returned `page-portrait`, both assets exist and the fact passes.

Why it matters: the work item says this fact catches "a deliberately renamed slug" ([`R5.28:122`](R5.28-ribbon-icon-and-form-refinement.md:122)). It catches a rename to a missing slug or a renamed XML row, not a swap between two existing slugs. The exact-map fact at [`RibbonGlyphAssetsTests.cs:282-296`](../tests/GanttCreator.AddIn.Tests/RibbonGlyphAssetsTests.cs:282) does catch the swap, so coverage exists; the claim about this fact alone is overstated.

Fix: assert the expected slug per row from a small table, or delete the new fact as redundant with the exact-map fact. Behaviour change: none.

### 5. A stale comment says the checker verifies the callback assets directly (P3)

Where: [`RibbonGlyphAssetsTests.cs:474-476`](../tests/GanttCreator.AddIn.Tests/RibbonGlyphAssetsTests.cs:474) says "The checker verifies these eight assets at 32 px directly". After increment 7 the checker has no callback-glyph list; the manifest records them, and this fact's `Assert.NotNull` is the proof. The list is ten, not eight.

Why it matters: the next reader will believe the script is the guard for the add-entity faces and may relax the fact.

Fix: say the manifest records the ten slugs and this fact proves the lookup resolves. Behaviour change: none.

### 6. The gate self-tests never exercise the low-alpha tolerance they depend on (P3)

Where: [`check-ribbon-glyphs.ps1:391-404`](../scripts/check-ribbon-glyphs.ps1:391) writes every synthetic pixel at alpha 255, so the `12 * alpha + 1` branch at [`check-ribbon-glyphs.ps1:293-301`](../scripts/check-ribbon-glyphs.ps1:293) is only tested at alpha 1.

Why it matters: the work item says that widening is why the neutral `repair|32` passes at all ([`R5.28:161`](R5.28-ribbon-icon-and-form-refinement.md:161)). The one regime the formula exists for is untested. A future tightening of the formula could break the excluded asset or, worse, the self-tests would not notice a formula that rejects legitimate antialiased edges.

Fix: add one low-alpha neutral pixel that must pass and one low-alpha third colour that must fail. Behaviour change: none.

### 7. The single-control allowlist is attribute-order dependent (P3)

Where: [`check-ribbon-glyphs.ps1:608-613`](../scripts/check-ribbon-glyphs.ps1:608).

What happens: the regex requires `id="..."` before `getImage="GetSizeImage"` on the same element. A new button written `<button getImage="GetSizeImage" id="btnX" .../>` is missed, so `$sizeImageIds` remains `btnSizeSetup` and the gate passes with a control whose assets the script never checks. This is the failure P2-1 was added to close.

Proof: inference from the regex; no XML was changed to reproduce it.

Fix: parse the XML and select elements by attribute, or check both orders and fail closed when a `GetSizeImage` element is missed. Behaviour change: none.

## Claims verified true

1. **The contract counts are measured.** `RibbonLayoutContractTests` pins 99 command ids ([`:342`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:342)), 112 gate-map entries ([`:437`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:437)) and 13 splits ([`:591`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:591)); the exact `onAction`, `onChange`, group, style-row and gallery sets are compared in the same class. The targeted suite passed 222/222, so the claims **99 / 46 / 2 / 112 / 13 / 20 / 0** hold.
2. **Glyph gate:** observed `OK: 44 control(s) and 114 glyph asset(s) verified across both palettes, with no imageMso and no orphan.` The 44 is the pre-A4 45 `GetGlyph` controls minus `btnCustomStylesEdit`.
3. **Determinism:** observed `verify: 114/114 byte-identical`. The count equals the 114 committed PNGs: 57 pairs × 2 palettes.
4. **The 130 → 114 drop is arithmetic honesty, not lost coverage.** The old gate counted references (the earlier run printed 132 while only 116 committed files existed). The new number is one manifest entry per committed PNG: 28 two-tone pairs (56 files) + 29 single pairs (58 files) = 114. Every `GetGlyph` control still resolves twice: XML id → catalogue entry, and catalogue slug/size → manifest entry → file, with orphans and missing files failing. The five `GetSizeImage` slugs are proven by [`GetSizeImage_maps_each_preset_to_its_orientation_glyph`](../tests/GanttCreator.AddIn.Tests/RibbonGlyphAssetsTests.cs:282) and the menu-row fact; the ten add-entity 32 px slugs by [`Every_entity_type_maps_into_the_ten_primary_glyphs`](../tests/GanttCreator.AddIn.Tests/RibbonGlyphAssetsTests.cs:472) through `AddEntityPrimaryImage` → `ForState(slug, 32)` → `RibbonImages.For`. The lock and column callbacks keep their existing per-state facts.
5. **The recolour scope held.** `git show --stat 9e8b5df` lists 56 PNGs, all `-32.png`, exactly the 28 slugs in plan table A; zero `-16.png`; no `repair` path. The manifest reports 56 two-tone files and 58 single files (28 sixteen-pixel pairs plus `repair|32`). `-Verify` regenerates all 114 and matches the committed bytes, so the 58 singles are byte-identical.
6. **`repair|32` is genuinely untouched.** It is absent from the commit and from the two-tone set; its manifest entry is `ink: Single`, `pair: neutral`, `excluded: true` with a written reason ([`ribbon-glyph-manifest.json:1206`](../scripts/ribbon-glyph-manifest.json:1206)). The Revision 3 note ([`plan:597`](RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:597)) is a correction of a plan error, not a widening: table A named 28 and omitted `repair`, so keeping it neutral is the narrower reading of D5. The plan's original "29 pairs at 16 px" ([`plan:55`](RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:55)) was wrong; the note fixes it.
7. **The colour model is principled, not tuned.** The gate projects each pixel onto the declared segment and compares premultiplied channels: `|p·α − E(t)·α| ≤ 12·α + 1` ([`check-ribbon-glyphs.ps1:287-306`](../scripts/check-ribbon-glyphs.ps1:287)). At α = 1 this is the plan's ±13 in straight units; the `+1` is the integer round-trip of a Pbgra32 render. The four Punch exceptions are exactly `remove|32`, `critical-span|32`, `critical-milestone|32`, `send-to-powerpoint|32` ([`check-ribbon-glyphs.ps1:91`](../scripts/check-ribbon-glyphs.ps1:91); manifest query). No tertiary role exists in the seven-role table, and the self-tests reject `#00B0F0` and an off-table role.
8. **D3 is a correction, not a retirement.** `btnCustomStylesEdit` is gone from the XML, the catalogue, `RibbonControlIds`, the state arm and every pin. `sepThemeStyles` is gone. No other command was removed or renamed in `9ab56ae`; the only XML deletions are those two elements. The re-pin to 99/112 is measured by the exact-set tests, not assumed.
9. **D2 holds.** The menu is exactly `sty1`..`sty20` ([`Ribbon.xml`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml)); row 1 is visible on the chart arm and reads `None`; zero user styles gives visible + disabled + `sty2` hidden ([`CustomStyleRibbonTests`](../tests/GanttCreator.AddIn.Tests/CustomStyleRibbonTests.cs), all passing). No separator-only menu and no titled separator exist.
10. **D1 holds.** `spbMargin` and `btnMarginSetup` both carry `GetMarginEnabled` ([`Ribbon.xml:296-300`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:296)); the four rows keep their gate. `GetMarginEnabled` ignores the control id and composes `GetEnabled(MarginSplit) && !IsCustomSize` ([`GanttRibbon.Callbacks.cs:1633-1641`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1633)), so the container, primary and rows all get the same answer. The fact re-parses the XML and asserts both attributes ([`GanttRibbonChartTests.cs:597-600`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:597)); moving either back to `GetEnabled` fails it.
11. **D4 holds.** One page, two `GroupBox` sections, no `TabControl`; `AutoScaleMode.Font` with `AutoScaleDimensions`, `MinimumSize`, `AcceptButton`/`CancelButton`; warning prefixed `Error: `. The seams survive: [`ShowPageSetupDialog(PageSetupForm)`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:601) is still virtual, [`SetValidatedRequestForTesting`](../src/GanttCreator.AddIn/PageSetupForm.cs:218) is present, and the two command-level test stubs still override it ([`GanttRibbonChartTests.cs:681`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:681)). The test diff adds four methods and changes no existing fact, so the nine existing facts are unchanged and pass.
12. **Documentation traceability passes.** `check-status` verified the R5.28 roadmap id and 964 evidence-command paths; `check-md-links` verified 283 files. R5.27 keeps its own reshape and ends with a successor pointer; the increment 1–3 narrative moved to R5.28.
13. **P2-1 and P2-2 are closed as the earlier review proposed.** The preset-to-asset equality fact and the `GetSizeImage` single-control allowlist landed in `410876e`; the R5.28 work item and roadmap row landed in `f1848fb`.
14. **`-Verify` is real.** It is documented ([`gen-ribbon-glyphs.ps1:39-49`](../scripts/gen-ribbon-glyphs.ps1:39)), renders to a temp folder, compares each SHA-256 with the committed PNG and the manifest, and exits non-zero on failure. `verify.ps1` runs it through `Invoke-Step` ([`verify.ps1:166-173`](../scripts/verify.ps1:166)), which exits on a non-zero native code ([`:91-95`](../scripts/verify.ps1:91)). It compares against the working tree, which equals `HEAD` because the clean-tree check runs first ([`:111-119`](../scripts/verify.ps1:111)).
15. **Nothing required was invented.** The WinForms members used (`AutoScaleDimensions`, `SizeFromClientSize`, `SystemFonts.MessageBoxFont`, `SystemColors.HotTrack`) compile and the solution builds; no RibbonX attribute, Excel-DNA callback or package was added.

## Claims verified false

1. **"Rows 2–20 read `CustomStyleOptions`, never `GetCustomStyleCount()`"** ([`R5.28:128`](R5.28-ribbon-icon-and-form-refinement.md:128), [`02-ARCHITECTURE.md:320`](../docs/02-ARCHITECTURE.md:320)). The emptiness predicate does; the row bound and the enablement bound read the `None`-inclusive count at [`GanttRibbon.Callbacks.cs:1479`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1479) and `:1510`. The behaviour is equivalent today; the sentence is false as written.
2. **`The_margin_gate_is_false_in_custom_size_and_true_for_a_fixed_preset`** ([`R5.28:58`](R5.28-ribbon-icon-and-form-refinement.md:58)) is not a test in the repository. The assertions live in the longer-named fact.
3. **"The checker verifies these eight assets at 32 px directly"** ([`RibbonGlyphAssetsTests.cs:474`](../tests/GanttCreator.AddIn.Tests/RibbonGlyphAssetsTests.cs:474)). After increment 7 the checker has no callback-glyph list, and the list is ten.
4. **The plan's "29 pairs / 58 files at 16 px"** ([`plan:55`](RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:55), `:587`). The shipped set is 28 pairs / 56 files at 16 px plus `repair|32`. The Revision 3 note corrects it; the note is legitimate, the original sentence is wrong.
5. **"A deliberately renamed slug fails [`Every_size_menu_preset_resolves_to_its_32px_pair`]"** ([`R5.28:122`](R5.28-ribbon-icon-and-form-refinement.md:122)). A rename to a missing slug fails; a swap between two existing slugs passes this fact. The exact-map fact catches the swap.

**Not verified, not false:** the historical test counts (130/130, 131/131, 141/141), the `verify-quick` 331.8 s run, the live Excel behaviours, and the owner-eye verdict on the 56 recoloured faces. They were not replayed.

## Is the branch ready for `verify.ps1` and a live-Excel gate?

**`verify.ps1`: yes, with one procedural condition.** The new step passes on its own (`verify: 114/114 byte-identical`), the ink/orphan gate passes, the docs gates pass, and the targeted suite passes 222/222. `verify.ps1` rejects any dirty or untracked path ([`verify.ps1:111-119`](../scripts/verify.ps1:111)); this review file is untracked, so commit it first, then run `verify.ps1` on the clean tree. If findings 1–7 are fixed first, run it after those commits.

**Live Excel: not yet demonstrated.** Increments 4–7 depend on host behaviour no offline test can prove: whole-split disablement and requery (D1); the menu with 0, 1 and 20 styles, including row enablement while open (D2/D3, U5/U6); the form at 100/150/200 % DPI, high contrast, keyboard-only Enter/Esc (D4); and the human eye on the 56 recoloured faces and the four Punch exceptions (D5). Run `pwsh -NoProfile -File scripts/verify-office.ps1` and record what the host showed before calling R5.28 done.

**Residual risk (outside this diff):** `verify.ps1` now proves glyph determinism but still relies on `verify-quick.ps1:112` for the ink/orphan rules. A developer running only the branch-final gate would miss a hand-edited palette. CI runs both; keep it that way.

**NEXT:** code mode applies finding 1 (one-line code change or two doc corrections) and findings 2–7 as a small hardening commit; the human runs the live Excel gate.
