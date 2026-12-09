# Review — R5.29 increments A and B

**Commits:** `1be3aae1` (indicator), `fff9b779` (neutral-first ink), `ec6d75b` (plan Revisions 4–6 record).

## Verdict

**Ship.** No blocker and no high finding. The code, tests, manifest and gate are sound. Two medium documentation findings should be corrected in a follow-up `docs:` change; neither blocks these commits.

**Scope:** the three commits, the shipped `Ribbon.xml`, the two callback files, the four AddIn test files they touch, both glyph scripts, the manifest, `ADR-0083`, the `ADR-0063` amendment, `docs/DECISIONS.md`, `docs/02-ARCHITECTURE.md`, the R5.29 work item, and Revisions 5–6 of the plan. Not reviewed: Excel/PowerPoint hosts, the rest of the AddIn, and the Core/Office projects beyond the build that the targeted tests forced.

**Counts:** 0 blockers, 0 high, 2 medium, 4 low.

**Top risk:** the plan of record misdescribes the house `toggleButton` arity, so a future implementer following Revision 6 literally would break the ribbon in the live host. The committed code does not follow that sentence and is correct.

---

## Blocking findings

None.

---

## Non-blocking findings

### 1. Revision 6 says the house menu toggles use a one-argument `onAction`; all five use two (P2)

**Where:** [`plans/RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md`](plans/RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1628), lines 1628–1632.

**What happens:** the table instructs the reader to "Copy one of these attribute sets verbatim" and describes `btnDurationCalendar`, `btnDurationWorking`, `btnToggleAutoRefresh`, `btnExportPngTargetClipboard` and `btnExportPngTargetFile` as carrying "one-argument `onAction`". That is false. Every one of those controls binds a two-argument callback:

- `btnDurationCalendar` and `btnDurationWorking` → `OnDurationModeClick(IRibbonControl, bool)` at [`GanttRibbon.Callbacks.cs`](src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:570); XML at [`Ribbon.xml`](src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:330) and `:331`.
- `btnToggleAutoRefresh` → `OnToggleAutoRefreshClick(IRibbonControl, bool)` at [`GanttRibbon.cs`](src/GanttCreator.AddIn/GanttRibbon.cs:524); XML at [`Ribbon.xml`](src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:351).
- `btnExportPngTargetClipboard` / `btnExportPngTargetFile` → `OnExportPngTargetClick(IRibbonControl, bool)` at [`GanttRibbon.cs`](src/GanttCreator.AddIn/GanttRibbon.cs:453); XML at [`Ribbon.xml`](src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:409) and `:410`.

Revision 6 also contradicts itself: step 4 on line 1641 correctly requires `(IRibbonControl control, bool pressed)`.

**Why it matters:** this is the instruction of record for the theme menu. A reader who copies the described pattern would bind a one-argument method to a toggleButton and hit the live-host "Callback signature mismatch". The committed rows avoid this, so the shipped product is correct and only the plan is wrong.

**Proof:** XML and method signatures read above; the five controls are menu children (or, for the two lock toggles, box children) and have shipped with two-argument handlers. The strict signature test described below passes against the shipped document.

**Correction required:** change the five "Attributes to copy" cells to say "two-argument `onAction(IRibbonControl, bool)`". No code change.

**Behaviour change:** none.

### 2. "Neutral-dominant" is enforced as a role rule, not as a measured mass rule (P2)

**Where:** [`scripts/check-ribbon-glyphs.ps1`](scripts/check-ribbon-glyphs.ps1:260) (`Test-DeclaredRole`) and [`scripts/check-ribbon-glyphs.ps1`](scripts/check-ribbon-glyphs.ps1:360) (`Test-AccentContrast`).

**What happens:** the gate enforces a neutral primary role, at most one accent role, a closed accent set and palette membership. It never measures how much of an icon's stroke is accent. In the manifest, 82 of 114 assets carry one accent (41 two-tone pairs), 28 are neutral-only (14 system slugs × 2) and 4 are single-chromatic solids (`refresh-chart`, `remove`). By distinct icon, 33 of 47 slugs contain colour and 14 are neutral-only. That count is expected under the owner's wording ("primary colours on the secondary sections"), not a breach.

The unmeasured part is the word "mass". Several icons have most *geometry items* in the accent:

- `initialise-sheet|32` accents items 2–4 of 4 ([`gen-ribbon-glyphs.ps1`](scripts/gen-ribbon-glyphs.ps1:585), geometry at `:196`–`:201`).
- `theme-settings|32` accents items 2–5 of 5 ([`gen-ribbon-glyphs.ps1`](scripts/gen-ribbon-glyphs.ps1:593), geometry at `:351`–`:357`).
- `splitter|32` accents 8 of 11 items ([`gen-ribbon-glyphs.ps1`](scripts/gen-ribbon-glyphs.ps1:599), geometry at `:292`–`:304`).

I checked the three. Item count is not area: `theme-settings` is a large gear outline plus four 0.5-unit dots; `splitter` is three long rails plus eight short marks; `initialise-sheet` is a page border plus three short text lines. All three are neutral-dominant by stroke length. `circle-dashed` is the weakest case because the accent alternates around the ring, close to half the stroke length.

**Why it matters:** the owner's headline requirement is neutral mass with colour only on secondary sections. The gate cannot reject a future icon whose accent swallows the stroke, because a single accent role still passes. The plan itself says area is not a usable proxy ([`plans/RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md`](plans/RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1316)), so this is a known limitation, not a hidden one.

**Proof:** manifest query (roles, accent counts) and geometry reads above; `Test-DeclaredRole` lines 260–271; no share ceiling exists anywhere in the gate.

**Correction required:** record the item share and the approximate stroke share per pair in the plan, and add the accent share to the live visual check. A hard gate is optional; if added, report rather than fail first. No change to shipped assets.

**Behaviour change:** none.

### 3. No unit test at the exact twenty-style boundary (P3)

**Where:** [`tests/GanttCreator.AddIn.Tests/CustomStyleRibbonTests.cs`](tests/GanttCreator.AddIn.Tests/CustomStyleRibbonTests.cs:696).

**What happens:** the "past the bank" test creates 21 user styles and selects the 21st (selected index 21), then asserts no row presses. It never exercises 19 user styles with the 19th selected (row `sty20` presses) or 20 user styles with the 20th selected (nothing presses). Those are the two sides of the off-by-one boundary the plan names.

**Why it matters:** `CustomStyleRowIndex` maps row `styN` to `N-1` ([`GanttRibbon.Callbacks.cs`](src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1598)); a future change that shifts the mapping would still pass the current test. The live gate names "twenty styles", so the gap is closed by hand, not by CI.

**Proof:** test bodies at lines 696–713 and 609–623.

**Correction required:** add one fact that arms 19 styles and asserts `sty20` pressed, and one that arms 20 and asserts nothing pressed.

```csharp
[Fact]
public void The_last_in_bank_row_presses_and_the_twentieth_style_presses_nothing()
{
    var selection = new TestSelectionIdentifier { Facts = SingleRow() };
    string[] nineteen = [.. Enumerable.Range(1, 19).Select(i => "S" + i)];
    var atNineteen = ArmWithRow(selection,
        Row(EntityTypeCatalog.Format(GanttEntityType.CustomActivity), "S19"), nineteen);
    Assert.True(GanttRibbon.GetCustomStyleRowPressed(StyleRow(20), atNineteen));

    RibbonStateService.Reset();
    string[] twenty = [.. Enumerable.Range(1, 20).Select(i => "S" + i)];
    var atTwenty = ArmWithRow(selection,
        Row(EntityTypeCatalog.Format(GanttEntityType.CustomActivity), "S20"), twenty);
    Assert.All(Enumerable.Range(1, 20),
        row => Assert.False(GanttRibbon.GetCustomStyleRowPressed(StyleRow(row), atTwenty)));
}
```

**Behaviour change:** none.

### 4. The two-accent refusal message says "carries no accent" (P3)

**Where:** [`scripts/check-ribbon-glyphs.ps1`](scripts/check-ribbon-glyphs.ps1:262).

**What happens:** the condition is `$accentCount -ne 1`, so an asset with two accents gets "general asset carries no accent". `Test-SingleAccent` also fires with "carries 2 accent roles (max 1)", so the failure is caught, but the first message is wrong.

**Why it matters:** the message is the only diagnostic a future author sees, and it points at the wrong defect. The work item itself quotes the correct message from a manual demonstration ([`docs/work-items/R5.29-ribbon-icon-colour-refinement.md`](docs/work-items/R5.29-ribbon-icon-colour-refinement.md:106)), so the two disagree.

**Correction required:**

```powershell
if ($twoToneRoles -contains $role -and $accentCount -ne 1) {
    return "$label`: $role asset carries $accentCount accent role(s); exactly 1 required"
}
```

**Behaviour change:** diagnostic text only.

### 5. The work item says no glyph geometry moves; `repair|32` gains an item (P3)

**Where:** [`docs/work-items/R5.29-ribbon-icon-colour-refinement.md`](docs/work-items/R5.29-ribbon-icon-colour-refinement.md:33).

**What happens:** the exclusion says "No command id, gate, split, group, gallery, keytip, control size or glyph geometry moves." The `repair` geometry table gains item 2, a re-stroke of the handle ([`gen-ribbon-glyphs.ps1`](scripts/gen-ribbon-glyphs.ps1:207)–`:215`, ink entry at `:609`). The rendered silhouette is unchanged because item 2 covers the same path, and the commit message says "repair|32 gains a blue handle", so the intent is clear. The exclusion sentence is still inaccurate.

**Why it matters:** a reviewer using the work item as the scope contract would flag the `repair` change as out of scope. The plan's R5.6 authorises it; the work item should say so.

**Correction required:** add "except the documented `repair|32` ink split, whose silhouette is unchanged" to the exclusion.

**Behaviour change:** none.

### 6. Pre-existing comment says 100 command ids; the pin is 99 (P3, pre-existing)

**Where:** [`tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs`](tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:26) versus `:342`.

**What happens:** the comment says "The 100 command-bearing ids", the assertion pins 99. This predates both commits and is not introduced here.

**Why it matters:** small, but the next reader will trust the comment before the assertion.

**Correction required:** change 100 to 99 when the file is next touched.

**Behaviour change:** none.

---

## Recomputed contrast table

Formula: WCAG 2.1 relative luminance, 0.03928 knee, `CR = (max(Ya,Yb)+0.05)/(min(Ya,Yb)+0.05)`. Worst endpoint of each band: light `#F3F2F1`, dark `#333333`.

| Ink | Role | Palette | Worst surface | Measured CR | Floor | Result |
|---|---|---|---|---|---|---|
| `#1F1F1F` | `neutral-light` | light | `#F3F2F1` | **14.742** | 3.0 | pass |
| `#F2F2F2` | `neutral-dark` | dark | `#333333` | **11.286** | 3.0 | pass |
| `#14487F` | `kroll-blue` | light | `#F3F2F1` | **8.299** | 3.0 | pass |
| `#4C9FC8` | `sky-blue` | dark | `#333333` | **4.272** | 3.0 | pass |
| `#215732` | `forest-green` | light | `#F3F2F1` | **7.592** | 3.0 | pass |
| `#46B56A` | `forest-green-lift` | dark | `#333333` | **4.860** | 3.0 | pass |
| `#D95C52` | `punch` | light | `#F3F2F1` | **3.352** | 3.0 | pass |
| `#D95C52` | `punch` | dark | `#333333` | **3.371** | 3.0 | pass |
| `#E2665C` | retired punch | light | `#F3F2F1` | **2.987** | 3.0 | refused |

The claimed values reproduce: 8.30, 4.27, 7.59, 4.86, 3.35, 3.37 and 2.987. The floor is a genuine 3.0 in the manifest, the gate, `ADR-0083` D2 and the work item. No waiver exists. The named break point checks out: `#D95C52` measures **3.003** on `#E6E6E6` and **2.866** on `#E1E1E1`.

Other endpoints, for completeness: `#14487F` on `#FFFFFF` 9.279; `#4C9FC8` on `#000000` 7.101; `#215732` on `#FFFFFF` 8.488; `#46B56A` on `#000000` 8.078; `#D95C52` on `#FFFFFF` 3.748 and on `#000000` 5.603.

The surface hexes are labelled an Office-version assumption in every prose location: gate comment ([`check-ribbon-glyphs.ps1`](scripts/check-ribbon-glyphs.ps1:76)), generator comment ([`gen-ribbon-glyphs.ps1`](scripts/gen-ribbon-glyphs.ps1:96)), `ADR-0083` D2 ([`docs/adr/0083-ribbon-glyph-accent-and-contrast-policy.md`](docs/adr/0083-ribbon-glyph-accent-and-contrast-policy.md:39)), `docs/02-ARCHITECTURE.md` ([`docs/02-ARCHITECTURE.md`](docs/02-ARCHITECTURE.md:338)), the work item and Revision 6. The manifest carries the bands as data with no label, which is acceptable because JSON cannot carry a comment and every reader of the data is labelled.

---

## The arity answer, stated plainly

Excel calls a `toggleButton`'s `onAction` with two arguments: the control and the new pressed state. The committed `styN` rows bind `OnCustomStyleRowPick(IRibbonControl, bool)` ([`GanttRibbon.Callbacks.cs`](src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1555)), which is the correct shape. All seven pre-existing toggleButton callbacks are also two-argument: `OnDurationModeClick`, `OnToggleAutoRefreshClick`, `OnToggleCellLockClick`, `OnToggleChartLockClick` and `OnExportPngTargetClick` ([`GanttRibbon.Callbacks.cs`](src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:570); [`GanttRibbon.cs`](src/GanttCreator.AddIn/GanttRibbon.cs:453), `:490`, `:504`, `:524`). There is no one-argument house pattern, and therefore no discrepancy to explain. The only false statement is in the plan (finding 1).

The signature test asserts arity per element type, not a global count. `_rules` carries a separate `button` rule (1 argument) and `toggleButton` rule (2 arguments) at [`tests/GanttCreator.AddIn.Tests/RibbonCallbackSignatureTests.cs`](tests/GanttCreator.AddIn.Tests/RibbonCallbackSignatureTests.cs:73); `MismatchedCallbacks` resolves the rule by the element's local name at `:143`; `IsCompatible` requires an exact parameter count at `:112`. The new `The_style_row_action_has_the_toggleButton_signature` test pins the two-argument rule at `:179`, and the existing positive control proves the validator rejects a wrong arity at `:211`.

I could not re-fetch the Microsoft Learn page: no `microsoft-learn` MCP tool is exposed in this session. The conclusion rests on the seven shipped two-argument callbacks and the repository's recorded live failure note ([`RibbonCallbackSignatureTests.cs`](tests/GanttCreator.AddIn.Tests/RibbonCallbackSignatureTests.cs:12)), which describes the exact host error this class of defect produces.

---

## Claims verified true

- **99 command ids** — pinned at [`RibbonLayoutContractTests.cs`](tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:342); 50 layout/XML tests passed.
- **46 `onAction`** — true as 46 distinct callback names (the plan's own definition). The document has 97 `onAction` attributes; the commit message and work item omit the word "names" and read ambiguously.
- **2 `onChange`** — counted; pinned by name.
- **112 gate-map entries** — pinned at `:437`.
- **13 splits** — pinned at `:593`; counted.
- **20 style rows** — counted (`sty1`–`sty20`).
- **0 galleries** — counted.
- **65 `button` / 27 `toggleButton`** — counted. Before the commit: 85 / 7, as the plan claims.
- **Glyph gate 44 controls / 114 assets** — observed: `OK: 44 control(s) and 114 glyph asset(s) verified across both palettes, with no imageMso and no orphan.`
- **86 changed / 28 byte-identical** — `git diff` counted 86; the 28 are exactly the 14 system slugs in both palettes (listed by the comparison command).
- **`-Verify` 114/114** — observed: `verify: 114/114 byte-identical`.
- **`RibbonGlyphCatalog.g.cs` unchanged** — `git diff --stat` for the file across the two commits is empty; no control, size or slug moved. `check-ribbon-icons.ps1` is also unchanged.
- **Contrast values** — all eight reproduce to three decimals (table above).
- **Floor 3.0, no waiver** — `contrastFloor = 3.0` in the manifest, gate and `ADR-0083` D2; the retired red is refused by a failing-input self-test at [`check-ribbon-glyphs.ps1`](scripts/check-ribbon-glyphs.ps1:862).
- **Dark green is a declared same-hue lift** — `forest-green-lift` is a separate role (`#46B56A`), justified in Revision 5.11.1 and listed in `ADR-0083` D1. `Test-AccentRole` forces `forest-green` to light and `forest-green-lift` to dark ([`check-ribbon-glyphs.ps1`](scripts/check-ribbon-glyphs.ps1:119)), and `Test-NeutralRamp` forces the solid role to use the lift on dark (`:329`). The two greens are never both valid on one palette.
- **`ADR-0083` amends D1 only** — header at `:6`, D1 wording at `:28`, D2–D7-unchanged statements at `:37` and `:71`; `ADR-0063` carries the amendment bullet after D1; `docs/DECISIONS.md` carries the ADR-0083 row and annotates ADR-0063.
- **Gate rules are wired, not merely defined** — `Test-DeclaredInk` runs at [`check-ribbon-glyphs.ps1`](scripts/check-ribbon-glyphs.ps1:1151), and inside it the role/ramp/accent/contrast/separation/reason checks run at `:531`–`:551`. The system and solid exact sets run unconditionally at `:1189` and `:1194`, so an empty manifest fails rather than passes. I read and verified these failing-input self-tests: retired `#E2665C`, `#D95C52` on both bands, `#D95C52` on `#E1E1E1`, `sky-blue` on light, the 12.6/50.3/18.4 L* separation cases, empty and unnamed system reasons, the fifteenth system slug, the third solid, `remove` declared two-tone and `refresh-chart` declared neutral.
- **Fourteen authored reasons** — present in the generator ([`gen-ribbon-glyphs.ps1`](scripts/gen-ribbon-glyphs.ps1:636)–`:649`) and in all 28 system manifest assets; none is empty. `Test-SystemReason` rejects empty, short and unnamed reasons and an unknown system slug ([`check-ribbon-glyphs.ps1`](scripts/check-ribbon-glyphs.ps1:430)).
- **The solids are genuinely single-ink** — manifest: `refresh-chart` light `#215732` / dark `#46B56A`, `remove` `#D95C52` on both, `ink = Single`, `accentRoles = []`, at 32 px. The pixel gate uses the zero-length-segment branch and proves every pixel is that one hex.
- **No unrelated asset changed** — the 86 changed files are exactly the non-system PNGs; no PNG was added or deleted.
- **`getPressed` is single-source and correctly gated** — it reuses `GetCustomStyleSelectedIndex` with `IsCustomStyleMenuAvailable` and nothing else ([`GanttRibbon.Callbacks.cs`](src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1535)). The three required edge cases are separately tested: unavailable selection → nothing (`:630`), blank/built-in/deleted → `None` (`:652`), past the bank → nothing (`:696`). Two pressed rows cannot occur because the predicate is `rowIndex == selectedIndex` for one selected index.
- **No stale check after a pick** — `SetCustomStyleKey` calls `Refresh()` (`RibbonStateService.State.cs:2070`), and `Refresh()` calls `Invalidate()` (`:1053`–`:1066`), so Excel re-queries the pressed state after the write.
- **`RibbonCallbackSignatureTests` asserts arity per element type** — see the arity section.
- **Targeted tests pass** — 37 tests in `RibbonCallbackSignatureTests` + `CustomStyleRibbonTests`, and 50 in `RibbonLayoutContractTests` + `GanttRibbonXmlTests`.

## Claims verified false or inexact

- **False:** Revision 6's claim that the five house menu toggleButtons use a one-argument `onAction` (finding 1).
- **Inexact:** the work item's "no glyph geometry moves" versus the `repair|32` item split (finding 5). The rendered silhouette is unchanged.
- **Ambiguous, not false:** "46 `onAction`" means 46 distinct callback names, not 46 attributes (97 attributes). The plan says names; the commit message and work item should say names too.

## Observable only on a live Excel host

These are owed, and no offline test substitutes for them:

- The five-theme surface sample: Colorful, White, Light Gray, Dark Gray, Black, at the build under test. Record theme, build, element, method and hex. A screenshot is not a sample.
- The check mark on a `toggleButton` that sits inside the theme menu: zero styles (row 1 visible and disabled, unpressed), one style, and twenty styles (row 20 shows the nineteenth style, unpressed; the twentieth has no row). Also a non-style cell (no check).
- A click on the already-pressed row leaves the check in place and re-assigns; a click that is refused leaves the previous check.
- Light and dark Office themes at 100/150/200 % DPI: `refresh-chart` reads as one green, `remove` as one red; the 41 two-tone faces read neutral-first, especially `circle-dashed`.
- The Excel-DNA callback binding itself: the workbook loads with no "Callback signature mismatch", and clicking a style row raises the two-argument handler.

## Evidence run

- `git show --stat` on all three commits; `git diff` for the 86/28 PNG split.
- `pwsh -NoProfile -File scripts/check-ribbon-glyphs.ps1` → OK line observed.
- `pwsh -NoProfile -File scripts/gen-ribbon-glyphs.ps1 -Verify` → `verify: 114/114 byte-identical`.
- `dotnet test` filters: 37 passed (`RibbonCallbackSignatureTests`, `CustomStyleRibbonTests`); 50 passed (`RibbonLayoutContractTests`, `GanttRibbonXmlTests`).
- Independent WCAG recomputation of every declared ink and the retired red.
- Manifest query for roles, accent counts, reasons, solids and band values.
- `git status --short` → clean after the review.

`scripts/verify.ps1` was **not run**, per the instruction; it was reported passing in 781.0 s.

**Next:** correct finding 1 in the plan and findings 4–6 in the same documentation tidy-up; add the boundary test from finding 3. No product code needs to change before merge.
