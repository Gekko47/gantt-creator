# Ribbon icon and form refinement — implementation review (increments 1–3)

**VERDICT: Approve.**

**SCOPE:** commits `2433d4d` (A3, theme glyph size), `0299973` (A5, Duplicate chart large), `01695bd` (A2, preset-driven size glyph) on `main`, and the files they touch. Excluded: increments 4–7 (A1 margin gating, A4 theme menu, A6 form, A7 recolour), the live Excel gate, and `verify.ps1`.

**METHOD:** every claim below was read from the committed files or produced by a command I ran. I rendered the glyph generator into `%TEMP%\glyphverify` (its `-ResourceDirectory` parameter) and compared hashes; the working tree stayed clean (`git status --short` empty afterwards). Targeted tests: 135 passed, 0 failed. `check-status.ps1` and `check-md-links.ps1` both pass.

**COUNTS:** 0 blocking, 0 high, 2 medium, 2 low.

**TOP RISK:** the preset-to-asset rule is written in four places with no equality test, so a future asset rename can ship a blank Size face while every gate stays green.

## Findings

| # | Severity | Where | Issue |
|---|----------|-------|-------|
| 1 | P2 | [`check-ribbon-glyphs.ps1:272`](../scripts/check-ribbon-glyphs.ps1:272), [`GanttRibbon.Callbacks.cs:1837`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1837) | Four copies of the preset-to-asset rule; the `GetSizeImage` allowlist skips per-control asset checking |
| 2 | P2 | [`RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:780`](RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:780) | Plan required a new `R5.28` work item and roadmap row in the first implementation commit; neither exists |
| 3 | P3 | [`RibbonGlyphAssetsTests.cs:106`](../tests/GanttCreator.AddIn.Tests/RibbonGlyphAssetsTests.cs:106) | Large-button anti-class positive control asserts membership, not the exact violation set |
| 4 | P3 | [`GanttRibbonChartTests.cs:204`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:204) | No negative pin that `spbSize` carries no `getImage` attribute |

### 1. The preset-to-asset rule is stated in four places (P2, non-blocking)

Where:
- the C# map, [`GanttRibbon.Callbacks.cs:1837`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1837) — `SizeGlyphSlug` returns `page-portrait`, `page-landscape`, `slide-16x9`, `slide-4x3`, `scaling`;
- the generator table, [`gen-ribbon-glyphs.ps1:447`](../scripts/gen-ribbon-glyphs.ps1:447) — the same five slugs as `slug|32` state glyphs;
- the checker list, [`check-ribbon-glyphs.ps1:364`](../scripts/check-ribbon-glyphs.ps1:364) — the same five slugs, independently typed;
- the gate's allowlist, [`check-ribbon-glyphs.ps1:272`](../scripts/check-ribbon-glyphs.ps1:272) — `GetSizeImage` is added by callback name only.

What happens: `btnSizeSetup` left the catalogue ([`RibbonGlyphCatalog.g.cs:102`](../src/GanttCreator.AddIn/RibbonGlyphCatalog.g.cs:102) no longer has the id), so the per-control XML-to-catalogue check at [`check-ribbon-glyphs.ps1:306`](../scripts/check-ribbon-glyphs.ps1:306) no longer covers it. The callback name is allowed globally, not for `btnSizeSetup` alone.

Why it matters: remove `slide-4x3` from the generator and the checker (two edits in the same file family), keep `SizeGlyphSlug` unchanged. The C# slug test still passes. The gate still passes. `RibbonGlyphAssets.ForState` then returns null for the 4:3 preset and the primary shows no face — with every gate green. The plan accepts this shape for increment 3 and closes it structurally in A7, so it is not a blocker today. It is still the one place a future edit can break the shipped behaviour silently.

Proof: reading, not a run. The gap is the absence of a test, so there is no failing command. The five assets all exist now and the gate passes — I ran it: `OK: 45 control(s) and 132 glyph asset(s) … no orphan.`

Fix (two small additions, behaviour-preserving):
- Pin every slug the callback can return to a real asset, in [`RibbonGlyphAssetsTests.cs`](../tests/GanttCreator.AddIn.Tests/RibbonGlyphAssetsTests.cs). The current tests cover only `page-portrait` and `slide-16x9` ([`:316`](../tests/GanttCreator.AddIn.Tests/RibbonGlyphAssetsTests.cs:316)).
- Stop the gate accepting `GetSizeImage` on any control: allow it only on the one control whose five assets the gate checks.

```csharp
[Theory]
[InlineData("page-portrait")]
[InlineData("page-landscape")]
[InlineData("slide-16x9")]
[InlineData("slide-4x3")]
[InlineData("scaling")]
public void Every_size_slug_resolves_at_32px(string slug) =>
    Assert.NotNull(RibbonGlyphAssets.ForState(slug, 32));
```

```powershell
$sizeImageIds = [regex]::Matches($ribbonText, 'id="([^"]+)"[^>]*getImage="GetSizeImage"') |
    ForEach-Object { $_.Groups[1].Value }
if (($sizeImageIds | Sort-Object -Unique) -join ',' -ne 'btnSizeSetup') {
    $failures.Add('GetSizeImage is declared by an unexpected control: ' + ($sizeImageIds -join ', '))
}
```

Behaviour change: none. The current slugs and assets are unchanged.

### 2. No `R5.28` work item and no roadmap row (P2, non-blocking)

Where: [`RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:778`](RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:778) and `:780` say the new work item is **R5.28**, must be created in the first implementation commit, the roadmap row must be added, and R5.27's record must not be edited except to point to the successor.

What happens: no `docs/work-items/R5.28-*.md` exists. `docs/03-ROADMAP.md` has no icon-refinement row. All three commits append sections to [`docs/work-items/R5.27-ribbon-layout-reshape.md:565`](../docs/work-items/R5.27-ribbon-layout-reshape.md:565), `:590`, `:616`.

Why it matters: the traceability chain from an owner ruling to a shipped change now runs through a work item the plan said was closed. A future reader looking for the icon-refinement scope finds it buried in a 650-line R5.27 record. This is a documentation cost, not a behaviour defect.

Proof: `dir /b docs\work-items` contains no R5.28 file; `findstr R5.28 docs\03-ROADMAP.md` returns nothing.

Fix: either create `docs/work-items/R5.28-ribbon-icon-and-form-refinement.md` and one roadmap row now, with the three increments' evidence moved or linked, or record an owner decision that these increments belong to R5.27 and amend the plan's §F line. Do not leave both statements standing.

Behaviour change: none.

### 3. The large-button positive control is weaker than its sibling (P3, non-blocking)

Where: [`RibbonGlyphAssetsTests.cs:106`](../tests/GanttCreator.AddIn.Tests/RibbonGlyphAssetsTests.cs:106).

What happens: `Assert.Contains(DuplicateChart, LargeGlyphViolations(doc, _ => 16))` proves the helper reports *some* violation. The split-primary sibling, [`RibbonGlyphAssetsTests.cs:354`](../tests/GanttCreator.AddIn.Tests/RibbonGlyphAssetsTests.cs:354), asserts the exact list. A helper that returned only the last offending id would pass the large-button control.

Why it matters: the first assertion (empty against the real catalogue) is the true check, so the risk is limited to a partial helper regression. Cheap to close.

Fix:

```csharp
Assert.Equal(
    [RibbonControlIds.DuplicateChart],
    LargeGlyphViolations(doc, id => id == RibbonControlIds.DuplicateChart ? 16 : 32));
```

Behaviour change: none.

### 4. No pin that the splitButton itself carries no image (P3, non-blocking)

Where: [`Ribbon.xml:279`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:279) is the `spbSize` element; [`GanttRibbonChartTests.cs:204`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:204) already holds the split element.

What happens: the tests pin the primary's `getImage="GetSizeImage"` but never assert `spbSize` has no `getImage`. The plan lists "no attribute on `spbSize`" as a must-not-change ([`RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:294`](RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:294)).

Why it matters: an illegal attribute added to the split would compile, pass every parsing test, and fail only when Excel loads the ribbon. One line closes it.

Fix, in the existing fact that already has `sizeSplit` in hand:

```csharp
Assert.Null(sizeSplit.Attribute("getImage"));
```

Behaviour change: none.

## Claims verified true

1. **One concern per commit.** No file from increments 4–7 is touched. Margin gating is untouched ([`Ribbon.xml:296`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:296) still `GetEnabled` on the margin primary), `btnCustomStylesEdit` still exists ([`RibbonGlyphCatalog.g.cs:100`](../src/GanttCreator.AddIn/RibbonGlyphCatalog.g.cs:100)), `PageSetupForm` is untouched, and no 16 px asset other than the deleted `duplicate-chart` pair changed.
2. **D6: four presets, each with its own icon, no new presets.** [`SizePreset.cs:65`](../src/GanttCreator.Core/SizePreset.cs:65) through `:101` holds exactly A4 portrait, A4 landscape, 16:9, 4:3 and the `Custom` key; no Letter, Legal or A5 exists in `src/`. The menu rows are unchanged. The ink bounding boxes prove genuine difference: page portrait is 17×29, page landscape 29×17, 16:9 slide 29×16 and 4:3 slide 23×17 ([`Resources`](../src/GanttCreator.AddIn/Resources)).
3. **D7: a size fix, not a redesign.** Commit `2433d4d` changes only the `Size` value in the generator's control table and regenerates; the `theme-settings` geometry record is untouched. The 16 px asset regenerates byte-identically, and the 32 px asset keeps the same full-bleed layout (ink bbox 1,1–30,30 at 32 px against 1,1–14,14 at 16 px; ink area 255 against 57, a 4.47× ratio for a 2× scale).
4. **`getImage` placement.** It is on the primary `button` at [`Ribbon.xml:280`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:280); `spbSize` at `:279` carries no image attribute.
5. **The callback is total and cannot serve a stale image.** [`SizeGlyphSlug`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1837) returns a slug for every input, with null and unknown falling back to `page-portrait`. The preset is re-read on every query at [`GanttRibbon.Callbacks.cs:1826`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1826); the only cache is the decoded picture per file suffix ([`RibbonImages.cs:44`](../src/GanttCreator.AddIn/RibbonImages.cs:44)), which is correct because the asset bytes are static. Tests prove two consecutive presets yield two different slugs and two decoding assets ([`RibbonGlyphAssetsTests.cs:316`](../tests/GanttCreator.AddIn.Tests/RibbonGlyphAssetsTests.cs:316)).
6. **The catalogue is generated, not hand-edited.** I ran `gen-ribbon-glyphs.ps1 -ResourceDirectory %TEMP%\glyphverify`: 116/116 committed PNGs are byte-identical (SHA-256), and the emitted `RibbonGlyphCatalog.g.cs` is line-identical to the committed 134-line file (0 differences). The five new slugs exist in both palettes at 32 px, and every filename matches its real pixel dimensions.
7. **No orphan from the deleted 16 px pair.** `duplicate-chart` appears only at 32 px in the catalogue ([`RibbonGlyphCatalog.g.cs:111`](../src/GanttCreator.AddIn/RibbonGlyphCatalog.g.cs:111)) and the generator ([`gen-ribbon-glyphs.ps1:420`](../scripts/gen-ribbon-glyphs.ps1:420)); no `duplicate-chart-16` reference remains; the gate reports no orphan.
8. **The orphan self-test is a real positive test.** It builds a referenced set, asserts a present name reports nothing, then asserts `brand-new-light-32.png` reports exactly one orphan ([`check-ribbon-glyphs.ps1:225`](../scripts/check-ribbon-glyphs.ps1:225)). This is the repo's required failing-input assertion.
9. **Duplicate chart obeys A5.** It is the last direct child of `grpSheet`, after `spbFix`, with `size="large"` ([`Ribbon.xml:378`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:378)). The stack is back to three rows. No command was removed: the id is still in `ExpectedCommandIds` and the count stays 100. The ordered gated pin moved once and its new position matches document order ([`GanttRibbonXmlTests.cs:528`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:528)).
10. **The new facts discriminate.** The two-preset fact asserts the exact slug sequence and that both real assets decode; it would fail if either preset fell back to one default. `The_size_image_callback_has_the_getImage_signature` ([`RibbonCallbackSignatureTests.cs:178`](../tests/GanttCreator.AddIn.Tests/RibbonCallbackSignatureTests.cs:178)) uses `Assert.Single`, so deleting the callback throws, and the generic signature fact also lists it as missing.
11. **Contract numbers, re-derived from `Ribbon.xml` by namespace-aware parse:** 100 command ids, 46 distinct `onAction`, 2 distinct `onChange`, 13 `splitButton`, 8 `group`, 0 `gallery`, 45 controls declaring `getImage="GetGlyph"`. The gate map is 100 commands + 13 splits = 113, which is the literal count in [`RibbonLayoutContractTests.cs:193`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:193). The glyph gate, run, prints `45 control(s) and 132 glyph asset(s)`. All six reported totals are correct.
12. **Docs and gates.** [`STATUS.md:1`](../docs/STATUS.md:1) through `:3`, [`02-ARCHITECTURE.md:313`](../docs/02-ARCHITECTURE.md:313), [`REPO-MAP.md:413`](../docs/REPO-MAP.md:413) and the three work-item sections (`:565`, `:590`, `:616`) state the counts and the D6/D7 rulings correctly. `check-status` and `check-md-links` pass.
13. **Nothing invented.** `size="large"` on a plain `button` is already used by `btnInitialiseSheet` and `btnRemove`; `getImage` returns `object`, matching the existing callback rule ([`RibbonCallbackSignatureTests.cs:59`](../tests/GanttCreator.AddIn.Tests/RibbonCallbackSignatureTests.cs:59)); no package, API or schema was added. The assets are embedded by the wildcard at [`GanttCreator.AddIn.csproj:79`](../src/GanttCreator.AddIn/GanttCreator.AddIn.csproj:79), so all five new slugs ship without a per-file entry.

## Claims verified false

None. Every number and every stated behaviour in the three commit bodies and the three STATUS entries that I could test held.

## Not verified

- **Live Excel repaint.** That picking a preset repaints the split face without reopening Excel is stated in the work item and belongs to `verify-office.ps1`. I did not run it. The code reads the preset on every query, so the offline evidence is consistent, but the host behaviour is unproven here.
- **The `splitButton`-has-no-image-slot claim.** It matches the shipped XML (every split's face is on its child) and the plan's cited Microsoft page (F-M1), but no Microsoft documentation tool is configured in this session, so I could not re-fetch the page.
- **The historical test runs** ("130/130", "131/131", "141/141"). They cannot be replayed at those commits without checking them out. The current tree passes an equivalent ribbon/layout/glyph filter: 135 passed, 0 failed.

## Safe to build increments 4–7 on this?

**Yes.** The interfaces increments 4–7 depend on are unchanged and green: `btnCustomStylesEdit` still exists for A4 to remove, the 16 px theme pair still exists for A4 to delete, the counts that A1 and A4 re-pin (100, 113, 13) are exactly as the plan states, and the generator reproduces every committed asset byte-for-byte. The two P2 findings are test and documentation hardening; they can land with increment 4 or as a small follow-up without touching any interface increments 4–7 use.
