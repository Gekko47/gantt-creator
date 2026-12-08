# Ribbon Format, Chart and Page setup — increment 3 implementation review

VERDICT: **Request changes.**
The shipped ribbon and C# are sound and the measured contract is exactly as reported. Three
source-of-truth documents make claims that the shipped tree contradicts, and one code path
computes the custom-width clamp from the wrong measurement. No user capability is lost.

SCOPE: the working tree of `R5.27` increment 3 — [`Ribbon.xml`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:1),
[`RibbonControlIds.cs`](../src/GanttCreator.AddIn/RibbonControlIds.cs:1), [`RibbonState.cs`](../src/GanttCreator.AddIn/RibbonState.cs:1),
[`GanttRibbon.Callbacks.cs`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1),
[`PageSetupRequest.cs`](../src/GanttCreator.AddIn/PageSetupRequest.cs:1), [`PageSetupForm.cs`](../src/GanttCreator.AddIn/PageSetupForm.cs:1),
[`RibbonStateService.State.cs`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:541), the thirteen AddIn test files,
the glyph generator and its 46-entry catalogue, and the `docs/` edits. Excluded: increments 1–2
as history (read only to judge the revert), the Core projects, and the live Excel host.

COUNTS (recomputed from the document, not from the pins): **74 command ids, 47 `onAction`,
2 `onChange`, 87 gate entries, 13 splits, 2 galleries, 0 duplicate ids.** All six match the
reported figures exactly. `git show HEAD` gives 73 / 46 / 4 / 9 splits, so the arithmetic
73 − 2 + 3 = 74, 46 + 1 = 47, 4 − 2 = 2 and 9 + 1 + 2 − 2 + 3 = 13 closes.

TOP RISK: the two `gallery` elements have never rendered in this repository, and no offline gate
can prove Excel draws them inside a split's menu. If the host rejects the element, the failure is
either an empty Size/Margin menu or, worse, no tab at all.

---

## 1. Findings, ranked by harm

| # | Severity | Class | Where | Issue |
|---|----------|-------|-------|-------|
| 1 | P1 | wrong output | [`RibbonStateService.State.cs:625`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:625) | The custom-width clamp measures the **pre-transition** state, so the page margin is included in the workable minimum. Can force a wider chart than requested. |
| 2 | P1 | false doc | [`02-ARCHITECTURE.md:303`](../docs/02-ARCHITECTURE.md:303) | Describes "the two date splits … their containers stay live on the Auto arm". Those splits were reverted in this change and do not exist. |
| 3 | P1 | false doc | [`03-ROADMAP.md:273`](../docs/03-ROADMAP.md:273) and [`03-ROADMAP.md:277`](../docs/03-ROADMAP.md:277) | States 73 command ids / 46 `onAction` / 4 `onChange`, "all twelve split containers", and a live-gate step where "a disabled date picker leaves Auto reachable through the live arrow". None is true after increment 3. |
| 4 | P1 | false doc | [`STATUS.md:1`](../docs/STATUS.md:1) | The same bullet reports AddIn **1,157 passed** and then **1,148** in the same entry. One of the two is not the final tree. |
| 5 | P2 | UX | [`RibbonStateService.State.cs:550`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:550) | "Custom size..." / "Custom margin..." open the form on the **current** preset, not on Custom. The user must select Custom again after clicking Custom. |
| 6 | P2 | test gap | [`PageSetupCommandTests.cs:143`](../tests/GanttCreator.AddIn.Tests/PageSetupCommandTests.cs:143) | No fact applies a `MarginKey = "Custom"` request, so the end-to-end "set a custom margin" write is unproven by tests (it is correct by inspection). |
| 7 | P3 | hidden error | [`RibbonStateService.State.cs:613`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:613) | `ApplyPageSetup` discards the validation message (`out _`), so a refused request is silent at that boundary. |
| 8 | P3 | weak pin | [`RibbonLayoutContractTests.cs:579`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:579) | `CommandIds` returns a `HashSet`, so a duplicated id would not fail the pin. Excel rejects a duplicated id outright. |
| 9 | P3 | clarity | [`RibbonGlyphAssetsTests.cs:160`](../tests/GanttCreator.AddIn.Tests/RibbonGlyphAssetsTests.cs:160) | `The_ribbon_declares_no_gallery_ids` now asserts something about `imageMso`, while the tab declares two `gallery` elements. The name reads as the opposite of the assertion. |
| 10 | P3 | labelling | [`GanttRibbon.Callbacks.cs:1608`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1608) | `lblSize` now shows only the preset name ("A4 (portrait)") and has lost the word "Size". The margin caption kept its subject ("Margin: …"). |

**Must-fix:** findings 2, 3 and 4. They are documentation edits only; no product code needs to
change to ship the behaviour. **Nice-to-have, pay back before the live gate:** findings 1, 5 and 6.
Findings 7–10 are tidy-ups for the next change to the same file.

### Finding 1 in detail — the custom-width clamp uses the wrong measurement

Where: [`RibbonStateService.State.cs:609`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:609).

What happens now:

```csharp
if (string.Equals(normalised.SizeKey, SizePresets.CustomKey, StringComparison.Ordinal))
{
    PlotMeasurement measurement = MeasurePlot(_hiddenColumns);   // :625  <-- still the OLD state
    double minimumCm = measurement.Measured
        ? measurement.WorkableMinimumWidthPt / (10.0 * SizePresets.PointsPerMillimetre)
        : CustomSizeCm.MinimumCm;
    ...
    _state = _state with { Preset = ..., IsCustomSize = true, SizeWidthCm = clampedWidth };
}
_state = WithMeasurement(_state, MeasurePlot(_hiddenColumns));    // :662  <-- the NEW state
```

`MeasurePlot` builds `rightChrome = (marginPt * 2) + chrome`, where
`marginPt = _state.IsCustomSize ? 0 : GanttPlotMargins.MarginPt(...)`
([`RibbonStateService.State.cs:108`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:108)),
and `WorkableMinimumWidthPt = PanelRightPt + LeftChromePt + RightChromePt + MinimumPlotWidthPt`
([`RibbonStateService.State.cs:57`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:57)).

The established setter reuses a single measurement taken while the state is **already** Custom
([`RibbonStateService.cs:1492`](../src/GanttCreator.AddIn/RibbonStateService.cs:1492)), so its
minimum excludes the margin. Opening the form from a fixed preset and choosing Custom is the one
path where the old state still carries a margin, so the minimum is inflated by exactly
`2 × margin`.

Concrete input: size A4 portrait with margin Normal (1.78 cm); the user opens the form, selects
Custom, types **10 cm**, presses OK. The documented rule (`SetSizeWidthCm`) would clamp to the
custom-size minimum. The shipped code clamps to that minimum **plus up to 3.56 cm**, and with a
stored Custom margin it can clamp up to 20 cm higher. The readout and the chart then show a width
the user did not ask for and cannot lower while the size is Custom, because the margin gallery is
disabled in that state.

Behaviour change of the fix: **yes** — the custom-size minimum stops including a page margin that
a custom size ignores. This matches the behaviour and the comment of `SetSizeWidthCm`.

```csharp
// Mark Custom first so the single measurement uses the custom-size chrome (margin ignored).
double bandWidth = CustomSizeCm.ClampWidth(normalised.WidthCm);
_state = _state with
{
    IsCustomSize = true,
    SizeWidthCm = bandWidth,
    Preset = SizePresets.Custom(CustomSizeCm.FromClampedWidth(bandWidth)),
};

PlotMeasurement measurement = MeasurePlot(_hiddenColumns);        // once, not twice
double minimumCm = measurement.Measured
    ? measurement.WorkableMinimumWidthPt / (10.0 * SizePresets.PointsPerMillimetre)
    : CustomSizeCm.MinimumCm;
double clampedWidth = Math.Max(bandWidth, Math.Max(CustomSizeCm.MinimumCm, minimumCm));

_state = WithMeasurement(
    _state with
    {
        SizeWidthCm = clampedWidth,
        Preset = SizePresets.Custom(CustomSizeCm.FromClampedWidth(clampedWidth)),
    },
    measurement);
```

This also removes the second host measurement on this path, which answers the brief's
"`MeasurePlot` is called once" question: today it is called **twice** on the Custom path and once
on the fixed-preset path.

### Finding 5 in detail — Custom opens the form on the wrong value

Where: [`RibbonStateService.State.cs:550`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:550)
builds the request from `_state.Preset?.Key` and `_state.Margin`, and
[`PageSetupForm.cs:271`](../src/GanttCreator.AddIn/PageSetupForm.cs:271) selects that index.

`OnSizeChange` sends `PageSetupSection.Size` only
([`GanttRibbon.Callbacks.cs:1640`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1640)), and
`OnMarginChange` sends `PageSetupSection.Margin` only
([`GanttRibbon.Callbacks.cs:1171`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1171)). So a
user on "A4 (portrait)" who clicks **Custom size...** gets a form with A4 selected and the width
box disabled. Pressing OK changes nothing. The same holds for **Custom margin...** while the
margin is Normal.

The plan's flow cost ("open → edit → OK") understates this: it is "open → select Custom again →
edit → OK". The smallest fix is one extra flag carried by the section, not a new command:

```csharp
internal bool ShowPageSetupDialog(PageSetupSection section = PageSetupSection.Size, bool selectCustom = false)
...
using PageSetupForm dialog = new(request, validated => writeSucceeded = ApplyPageSetup(validated))
{
    Section = section,
    HeightText = GetPageHeightCm(),
    SelectCustomOnOpen = selectCustom,
};
```

`OnSizeChange`'s `SizeCustom` branch and `OnMarginChange`'s `Custom` branch pass `true`; the two
primaries pass `false`. `PopulateFromRequest` then selects the Custom index and keeps the prefilled
width/margin, which is what "opening the form for Custom" should mean.

---

## 2. Working-tree hygiene

`git status --short` and `git ls-files --others --exclude-standard`, run on 2026-12-08:

| State | Path | Commit? |
|---|---|---|
| `M` staged | [`docs/02-ARCHITECTURE.md`](../docs/02-ARCHITECTURE.md:303), [`docs/03-ROADMAP.md`](../docs/03-ROADMAP.md:273), [`docs/REPO-MAP.md`](../docs/REPO-MAP.md:363), [`docs/STATUS.md`](../docs/STATUS.md:1) | Yes, after findings 2–4 are fixed |
| `A` staged | [`docs/work-items/R5.27-ribbon-layout-reshape.md`](../docs/work-items/R5.27-ribbon-layout-reshape.md:351) and the five increment 1–2 plan/review documents | Yes |
| `M` staged | [`scripts/gen-ribbon-glyphs.ps1`](../scripts/gen-ribbon-glyphs.ps1:235) | **Yes** — the catalogue is generated from it |
| `M` staged | [`RibbonGlyphCatalog.g.cs`](../src/GanttCreator.AddIn/RibbonGlyphCatalog.g.cs:97) | **Yes** — generated, and the glyph gate reads it |
| `A` staged | `Resources/scaling-dark-32.png`, `scaling-light-32.png`, `scan-dark-32.png`, `scan-light-32.png` | **Yes** — all 106 PNGs under `Resources/` are tracked, so these four are not strays |
| `M`/`A` staged | the ten source/test files and three new test files | Yes |
| `??` untracked | `plans/RIBBON-FORMAT-CHART-PAGE-SETUP-PLAN.md`, `plans/RIBBON-FORMAT-CHART-PAGE-SETUP-PLAN-REVIEW.md` | **Add them** — every earlier increment's plan and review is staged; leaving these two out lands the code without its design record |
| ignored | `.gantgen/`, `_artifacts/`, `scripts/_artifacts/` | No — already covered by `.gitignore`; nothing to remove |

Nothing in the staged set must be removed. Nothing generated by a build or by a probe is staged.
The only hygiene action is to `git add` the two untracked plan documents.

The glyph artefacts belong: the gate at
[`check-ribbon-glyphs.ps1:375`](../scripts/check-ribbon-glyphs.ps1:375) prints "N control(s) and M
glyph asset(s)", the catalogue holds exactly **46** entries and [`Ribbon.xml`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:1)
holds exactly **46** `getImage="GetGlyph"` uses, and 124 is the gate's own asset arithmetic
(46 catalogue pairs + 10 primary-glyph pairs + 6 column-state pairs = 124). The counts are
corroborated, not merely asserted.

---

## 3. Structure and revert verification

**The revert is exact.** I compared each date row with `git show HEAD:` (HEAD predates R5.27, so it
is the pre-increment-2 surface) and the four element lines are character-for-character the same:

- `boxPlotStart`: `lblPlotStartDate` → `edtPlotStartDate` (`SD`, `getText`, `GetPlotStartDateEnabled`, `OnPlotStartDateChange`, `sizeString`) → `btnPlotStartCalendar` (`SC`, `showLabel="false"`, `GetGlyph`, `GetEnabled`, `OnPlotStartCalendarClick`) → `chkPlotStartAuto` (`SA`, `getPressed="GetPlotStartAuto"`, `GetEnabled`, `OnPlotStartAutoClick`), at [`Ribbon.xml:212`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:212).
- `boxPlotFinish`: the mirror at [`Ribbon.xml:220`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:220).
- No split survives inside `boxChartDates`. The only occurrences of the four retired split/menu
  constants or the two retired edit-box ids in source, tests or scripts are a comment and negative
  assertions ([`RibbonControlIds.cs:313`](../src/GanttCreator.AddIn/RibbonControlIds.cs:313),
  [`RibbonStateGateTests.cs:146`](../tests/GanttCreator.AddIn.Tests/RibbonStateGateTests.cs:146),
  [`GanttRibbonXmlTests.cs:657`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:657)).
  `git grep` finds no live reference, so the constants are genuinely gone, not shadowed.

**Format is two vertical columns.** [`grpLabels`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:150)
has exactly two `box` children: `boxFormatColumn` (vertical: `btnChartTitle`, `boxDescriptionLabel`,
`boxDateLabel`) and `boxFormatTheme` (vertical: `spbThemeSettings`, `boxCustomStyle`). `boxFormatRows`
is gone. `ddnCustomStyle` keeps its id, its five callbacks and its `GetEnabled` arm
([`Ribbon.xml:187`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:187)), so per-row assignment
still works. The theme split's menu is non-empty (one `button`,
[`Ribbon.xml:180`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:180)) and its one row **is a
behavioural duplicate of its primary** — both call `OnThemeSettingsClick`. That is exactly the cost
the plan accepted as D3-1(a) and recorded in the XML comment, not a hidden surprise. The owner's
"custom style as a split menu" is not delivered; `ddnCustomStyle` is still a drop-down.

**Size and Margin.** [`spbSize`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:260) and
[`spbMargin`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:275) are `large` splits, each with a
`button` primary and a one-`gallery` menu. The galleries keep the `ddnSize`/`ddnMargin` ids and the
3-argument `onAction` / 1-argument `getSelectedItemIndex`
([`Ribbon.xml:263`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:263),
[`Ribbon.xml:278`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:278)), so `OnSizeChange`,
`OnMarginChange`, `GetSize` and `GetMargin` are untouched in shape. The four `item`s keep `id` and
`label`; `columns="1"` and `showItemLabel="true"` are the only additions. The truth table arms every
new gated id ([`RibbonState.cs:413`](../src/GanttCreator.AddIn/RibbonState.cs:413)) and no longer
names the two date-split `or` clauses ([`RibbonState.cs:379`](../src/GanttCreator.AddIn/RibbonState.cs:379)).

---

## 4. Gallery legality and render risk

**Documentation check unavailable in this session.** This mode has no Microsoft Learn or Context7
tool, and `DocumentFormat.OpenXml` is not installed in the package cache, so I could not re-fetch
`MenuRegular` / `GalleryRegular` or reflect `CT_GalleryRegular`'s base type. What I can state is the
provenance of the claim: the plan cites **MenuRegular** (gallery is a `CT_MenuRegular` child),
**GalleryRegular** (`CT_GalleryRegular` extends `CT_DropDownRegular`, inherits `onAction`,
`getSelectedItemIndex`, `getEnabled`, `keytip`, `screentip`, `supertip`, and adds
`columns`/`rows`/`itemWidth`/`itemHeight`/`showItemLabel`) and the **2007 Fluent UI Part 3** callback
table (`gallery.onAction` = `(control, selectedId, index)`, `gallery.getSelectedItemIndex` =
`(control)`). The repository now encodes that claim as an executable rule at
[`RibbonCallbackSignatureTests.cs:56`](../tests/GanttCreator.AddIn.Tests/RibbonCallbackSignatureTests.cs:56)
and [`:79`](../tests/GanttCreator.AddIn.Tests/RibbonCallbackSignatureTests.cs:79), so if the premise is
wrong the gate is wrong in the same direction. Treat the legality as **cited, not independently
re-verified**.

What is verified offline: the two retained handlers really have the arities the shape needs —
`OnSizeChange`/`OnMarginChange` are `(control, id, index)`
([`GanttRibbon.Callbacks.cs:1640`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1640),
[`:1171`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:1171)) and `GetSize`/`GetMargin` are
`(control)` getters. If Excel dispatches `gallery` callbacks, nothing else has to change.

**The render risk, plainly.** This repository has never rendered a gallery, and no offline test can
prove Excel draws one. Two failure modes, in rising harm:

1. The gallery renders as an empty or unlabelled pane, or ignores `columns="1"`/`showItemLabel`.
   The user sees a menu with no usable preset rows. Size and margin presets are then still
   reachable through the two primaries, because the form carries the size combo and the margin
   combo. Only the one-click preset path is lost.
2. Excel refuses the element and drops the whole custom UI. The Gantt Creator tab disappears and
   every command becomes unreachable. This is the catastrophic case, and it is the reason the
   plan called the gallery "one unshipped control type".

The current shape mitigates case 1 by design (the two primaries are `GetEnabled` and stay live);
nothing mitigates case 2 except the fallback the plan costed (tick-button rows at 81 command ids).

---

## 5. Form correctness — the apply sequence as shipped

Prefill ([`RibbonStateService.State.cs:550`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:550)):
`Preset?.Key ?? Default.Key`, `GetSizeWidthCm()`, `_state.Margin.ToString()`, `_state.MarginCm`.
`GetSizeWidthCm()` returns the stored custom width when Custom, else the live composition width
([`RibbonStateService.cs:1605`](../src/GanttCreator.AddIn/RibbonStateService.cs:1605)) — the same
value `SetCustomSizeMode` adopts
([`RibbonStateService.cs:1454`](../src/GanttCreator.AddIn/RibbonStateService.cs:1454)). So the
"you land on the width you were looking at" behaviour survives.

| Requirement | Result |
|---|---|
| Prefill matches the snapshot | **Yes** — [`ShowPageSetupDialog_prefills_the_form_from_the_snapshot`](../tests/GanttCreator.AddIn.Tests/PageSetupCommandTests.cs:229) asserts all four fields. |
| One OK is exactly one write | **Yes** — the dialog writes through its seam and sets `WroteRequest` ([`PageSetupForm.cs:355`](../src/GanttCreator.AddIn/PageSetupForm.cs:355)); the service only writes itself when `!dialog.WroteRequest` ([`RibbonStateService.State.cs:567`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:567)). Both paths are asserted `Times.Once`. |
| Cancel writes nothing | **Yes** — the only write call is inside `OkButton_Click`; the service's post-check requires `DialogResult.OK`. Asserted `Times.Never` and on the form. |
| Unknown keys / non-finite values refused with a message | **Yes at the form** ([`PageSetupRequest.cs:79`](../src/GanttCreator.AddIn/PageSetupRequest.cs:79), [`:94`](../src/GanttCreator.AddIn/PageSetupRequest.cs:94), [`:111`](../src/GanttCreator.AddIn/PageSetupRequest.cs:111)); **no message at the service**, because `ApplyPageSetup` passes `out _` ([`RibbonStateService.State.cs:613`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:613)). Finding 7. |
| Finite out-of-band cm clamped (plan rule) | **Yes** — `CustomSizeCm.ClampWidth` and `Math.Clamp(..., MinimumCustomCm, MaximumCustomCm)` ([`PageSetupRequest.cs:117`](../src/GanttCreator.AddIn/PageSetupRequest.cs:117)). The work-item deviation note is accurate. |
| Refused write restores the complete snapshot | **Yes** — `_state = snapshot` at [`RibbonStateService.State.cs:667`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:667), then `Invalidate()`. |
| `Invalidate` on both paths | **Yes** for the apply path ([`RibbonStateService.State.cs:670`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:670)); the two early returns cannot mutate state, so no repaint is owed. |
| `MeasurePlot` once | **No** — twice on the Custom path (findings 1). Once on the fixed-preset path. |
| No `Thread.Sleep`, no `Task.Run` around COM | **Yes** — none in the three new/changed files. |
| No analyzer suppression | **One**, and it is the approved form: a single-site `[SuppressMessage("Microsoft.Globalization", "CA1303")]` with a written justification at [`PageSetupForm.cs:212`](../src/GanttCreator.AddIn/PageSetupForm.cs:212), the same idiom `ThemeSettingsForm` uses eleven times. `ShowPageSetupDialog` also carries an inline `CA1031` with a written reason and restores it on the same path ([`RibbonStateService.State.cs:547`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:547)). |

**The modal risk the implementer reported.** The production path constructs `PageSetupForm` at
[`RibbonStateService.State.cs:556`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:556) *before*
calling the virtual seam at [`:567`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:567). So a
test cannot substitute the form object, only its result. **This is acceptable, not a defect:** the
constructor performs no I/O, no write and no dialog; it enables the prefill assertion; and if
construction throws (for example off an STA thread) the surrounding `CA1031` converts it to
`false`, which fails a test visibly rather than hanging. The residual gap is that a defect inside
`PageSetupForm`'s construction is caught only by `PageSetupFormTests`, which run on an STA thread.

**One write, one `TryPersistPlotLayout`.** `ApplyPageSetup` calls `TryPersistPlotLayout()` once
([`RibbonStateService.State.cs:664`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:664)) after
one `WithMeasurement`. `TryWriteSettings` routes to per-chart overrides as before, and the fixed
preset keeps the stored width cache while a custom size keeps the stored margin pair — both as the
plan describes.

---

## 6. Capability table

| # | Capability | Before | After | Verdict |
|---|---|---|---|---|
| 1 | Choose a page preset | `ddnSize` items | gallery items, same ids, same 3-argument handler | Preserved |
| 2 | See the current preset while closed | drop-down face | `lblSize` → `GetSizeCaptionLabel` (“A4 (portrait)”) | Preserved; the word “Size” is gone (finding 10) |
| 3 | Set a custom width | Custom item, then type in `edtSizeWidthCm` | Custom item → form → OK | Preserved; flow changed (authorised) |
| 4 | See the live width | `edtSizeWidthCm` (`GetSizeWidthCm`, F2) | `lblPlotWidth` (`GetPageWidthCm`, F2 of `Preset.WidthPt`) | Preserved — identical number and formatting for both preset and Custom |
| 5 | See the measured height | `lblPlotHeight` | unchanged | Preserved |
| 6 | Choose a margin preset | `ddnMargin` items | gallery items, same ids | Preserved |
| 7 | See the current margin while closed | drop-down face | `lblMargin` → “Margin: Normal (1.78 cm)” | Preserved |
| 8 | Set a custom margin | Custom item, then type in `edtMarginCm` | Custom item → form → OK | Preserved by code; **unproven by a test** (finding 6) |
| 9 | Margins ignored while size is Custom | whole drop-down disabled | gallery disabled, split/primary live | Preserved and improved (the primary is the escape path) |
| 10 | Open Theme settings / manage styles / assign a style | button + drop-down | split primary + menu row + unchanged drop-down | Preserved; the menu row duplicates the primary |
| 11 | Choose/derive/type plot dates | picker, Auto, edit box | identical to the pre-increment-2 tree | Preserved exactly |
| 12 | Set a preset from the form | — | new: the form’s size combo | Added |

**Nothing a user could do before is impossible now.** The two typing paths moved into the form,
which the brief authorises. Two interaction costs are real and should be stated to the owner:
the Custom item needs one extra selection in the form (finding 5), and every custom edit now costs
a modal round trip.

**Is the projecting caption a genuinely lossless replacement for `edtMarginCm`?** As a readout,
yes, with three qualifications, none of which loses a capability:
the caption prints two decimals where the box printed the stored value at full precision; it shows
the **effective** margin through `GanttPlotMargins.MarginPt` (clamped) rather than the raw stored
string; and it still shows a margin while the size is Custom, exactly as the disabled box did.
The caption is arguably more honest, because it shows the value the render will use. The edit
capability moved to the form as authorised.

---

## 7. Recalculated counts and exact id sets

Measured from [`Ribbon.xml`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:1) with an XML
query, not from the pins:

| Metric | HEAD | Shipped | Retired | Added |
|---|---|---|---|---|
| Command ids (`button`/`toggleButton`/`dropDown`/`gallery`/`editBox`/`checkBox`) | 73 | **74** | `edtSizeWidthCm`, `edtMarginCm` | `btnSizeSetup`, `btnMarginSetup`, `btnCustomStylesEdit` |
| `onAction` names | 46 | **47** | none | `OnPageSetupClick` |
| `onChange` names | 4 | **2** | `OnSizeWidthCmChange`, `OnMarginCmChange` | none |
| Gate entries (commands + splits) | — | **87** | 2 edit boxes, 2 date splits | 3 primaries, 3 splits |
| Splits | 9 | **13** | `spbPlotStart`, `spbPlotFinish` | `spbThemeSettings`, `spbSize`, `spbMargin` |
| Galleries | 0 | **2** | — | `ddnSize`, `ddnMargin` (ids retained) |

Split ids in document order: `spbAddActivity`, `spbAddMilestone`, `spbAddElements`,
`spbPasteActivities`, `spbColumnVisibility`, `spbThemeSettings`, `spbSize`, `spbMargin`,
`spbDurationMode`, `spbRefresh`, `spbFix`, `spbCopySend`, `spbExportPng`.
The two `onChange` values really are `OnPlotStartDateChange` and `OnPlotFinishDateChange`, both on
`editBox` elements, and
[`Every_callback_name_is_retained_and_resolves`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:359)
asserts that no `onChange` sits on any other element type. No orphaned `onChange` remains.
No id is duplicated anywhere in the document.

---

## 8. Test integrity, fact by fact

| Fact | Action | Verdict |
|---|---|---|
| `The_date_rows_keep_the_picker_direct_and_put_auto_in_its_menu` | → `The_date_rows_keep_the_picker_as_a_sibling_and_carry_no_split` ([`RibbonLayoutContractTests.cs:470`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:470)) | **Stronger** — pins the four-element order, every attribute, and the absence of any split in the column. |
| `The_date_splits_stay_enabled_while_auto_is_checked` | → `The_date_picker_is_disabled_while_auto_is_checked_and_the_auto_box_stays_live` ([`RibbonStateGateTests.cs:111`](../tests/GanttCreator.AddIn.Tests/RibbonStateGateTests.cs:111)) | **Stronger** — no-chart state, armed state, and the containers’ absence. |
| `Chart_group_declares_the_time_scale_dropdown` | renamed, now also pins both galleries | **Stronger** — a second drop-down and a missing gallery both fail. |
| `The_size_dropdown_items_are_the_size_preset_catalogue_in_order` | gallery equivalent ([`GanttRibbonChartTests.cs:687`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:687)) | **Equivalent** — same ids, same order, same “every item resolves” contract. |
| `The_format_group_holds_title_theme_and_custom_style` | → `The_format_group_has_two_columns_one_carrying_the_theme_split` ([`GanttRibbonXmlTests.cs:109`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:109)) | **Stronger** — both columns, the dissolved wrapper, the split row and the unchanged drop-down. |
| `Chart_size_column_declares_dimensions_presets_and_margin` | → `Chart_size_column_declares_size_and_margin_splits_and_live_readouts` ([`GanttRibbonChartTests.cs:149`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:149)) | **Stronger** — adds the captions, the readout order and “no `editBox` in the column”. |
| `Plot_measure_row_is_the_width_box_and_the_height_label` | → `Plot_readouts_are_two_stacked_projected_labels` ([`GanttRibbonXmlTests.cs:637`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:637)) | **Stronger** — pins the projections and the absence of all four retired controls. |
| `Custom_mode_enables_the_width_box` | → `Custom_mode_disables_the_margin_gallery_and_keeps_the_primary_live` ([`GanttRibbonChartTests.cs:568`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:568)) | **Stronger for the new shape**; the width-box half retired with its subject. |
| `OnSizeChange_custom_enters_custom_mode` | → `OnSizeChange_custom_opens_the_page_setup_form_on_the_size_section` ([`GanttRibbonChartTests.cs:540`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:540)) | **Stronger** — also asserts `IsCustomSize()` is still false, i.e. no premature mutation. |
| `Margin_and_width_gates_are_disabled_when_the_active_sheet_is_not_the_gantt_sheet` | retargeted ([`RibbonStateGateTests.cs:222`](../tests/GanttCreator.AddIn.Tests/RibbonStateGateTests.cs:222)) | **Margin half preserved and widened** (gallery + split + primary + the composed getter). **Width half is now vacuous** (`Assert.NotNull` on a string getter), accepted because the control and its gate no longer exist. |
| `The_size_dropdown_carries_no_glyph` | deleted by name → `The_size_and_margin_primaries_carry_a_glyph_and_every_menu_row_carries_no_picture` ([`RibbonGlyphAssetsTests.cs:187`](../tests/GanttCreator.AddIn.Tests/RibbonGlyphAssetsTests.cs:187)) | **Stronger** — two primaries positive, two galleries and nine items negative. |
| `OnSizeWidthCmChange_clamps_to_the_band` | deleted with its handler | **Coverage preserved** by `TryValidate_clamps_finite_out_of_band_values` ([`PageSetupCommandTests.cs:84`](../tests/GanttCreator.AddIn.Tests/PageSetupCommandTests.cs:84)) for the upper band; the lower band is not asserted directly. |
| `OnMarginCmChange_forwards_the_parsed_cm_to_the_service` / `..._refuses_an_unparsable_value` | deleted with their handler | **Subject removed** (no free-text box). Forwarding is covered by the `MarginCm` write assertions; “unparsable text” has no successor because the input type is now a band-bounded `NumericUpDown`. |
| `RibbonValueContractTests` getter facts | retargeted, plus a value fact ([`RibbonValueContractTests.cs:70`](../tests/GanttCreator.AddIn.Tests/RibbonValueContractTests.cs:70)) | **Stronger** — the projections now have value assertions, not only non-null ones. |
| `Every_command_keeps_its_id`, `Every_callback_name_is_retained_and_resolves`, `Every_control_and_split_container_keeps_its_gate_attribute`, `Every_split_button_is_one_primary_plus_one_non_empty_menu` | baselines rewritten to 74 / 47 / 2 / 87 / 13 | **Equivalent set equality plus the existing positive controls**; the `gallery` element type is now counted, so the two retained ids cannot silently drop out. |
| New `PageSetupCommandTests` (12 facts) and `PageSetupFormTests` (7 facts) | added | Cover validation, clamping, one write, cancel, refusal restore, section routing, prefill, field enablement, read-only height. Gap: no `MarginKey = "Custom"` apply (finding 6). |

**The `RibbonDropdownContractTests` question.** The stub does not merely prove “a stub was
called”. For the Custom item the test asserts the exact section
(`OpenedSection == PageSetupSection.Margin` / `.Size`) and continues without asserting an index, so
a handler that swallowed Custom or sent the wrong section fails. It also proves no mutation happens
on that route. It does **not** prove that OK then writes `Margin = Custom`, because that is a
different test surface; that gap is finding 6. Verdict: the Custom route is still proven; the
end-to-end custom-margin write is not.

**The 2026-12-02 guard.** It still guards the same defect: the original bug was that the margin’s
dedicated getter read only the Custom-size fact and stayed enabled with no chart. The test still
asserts `Assert.False(GanttRibbon.GetMarginEnabled(null, service))` on a non-Gantt sheet, and adds
the gallery, the split and the primary. The width half was retargeted to a getter that cannot fail,
which proves nothing; that is a weakening of a vacuous half, not of the guard.

---

## 9. Docs honesty

| Document | Claim | Verdict |
|---|---|---|
| [`02-ARCHITECTURE.md:303`](../docs/02-ARCHITECTURE.md:303) | “the two date splits are the deliberate exception — their containers stay live on the Auto arm” | **False.** No date split exists. Blocking. |
| [`02-ARCHITECTURE.md:222`](../docs/02-ARCHITECTURE.md:222) | “no command was removed, renamed or re-gated by that reshape” | **Misleading after increment 3.** R5.27 as a whole retires two command ids and renames none. It was true of increment 1 only. Blocking alongside the line above. |
| [`03-ROADMAP.md:273`](../docs/03-ROADMAP.md:273) | “the 73 command ids, the 46 `onAction` and 4 `onChange` … all twelve split containers”, and “a disabled date picker leaves Auto reachable through the live arrow” | **False.** 74/47/2/13, and there is no arrow on a date row. Blocking. |
| [`03-ROADMAP.md:277`](../docs/03-ROADMAP.md:277) | “the same 73 command-bearing ids and the same 46 `onAction` / 4 `onChange` callbacks ship” | **False.** Blocking. |
| [`STATUS.md:1`](../docs/STATUS.md:1) | `dotnet test …` “**1,157 passed**” and, later in the same entry, “AddIn **1,148**” | **Contradictory.** The reported and gate-observed final figure is 1,148. Blocking. |
| [`STATUS.md:1`](../docs/STATUS.md:1) | “one `WithMeasurement(MeasurePlot(...))`” | **Literally true, materially incomplete** — two `MeasurePlot` calls stand behind it (finding 1). |
| [`REPO-MAP.md:363`](../docs/REPO-MAP.md:363) | Eight groups; five `Mode != FirstRun` groups; the controls and constants that moved; the “no replacement control” sentence; “twelve facts” and “three positive controls” | **Accurate.** Twelve `[Fact]`s in `RibbonLayoutContractTests`, three positive controls, five `Mode != FirstRun` groups, and the retired ids have no replacement control. |
| [`work-items/R5.27…:441`](../docs/work-items/R5.27-ribbon-layout-reshape.md:441) | 74 / 47 / 2 / 87 / 13 / 2; the deviation on clamping; the moved-fact list | **Accurate** except that “`ApplyPageSetup` implements the reviewed sequence exactly” inherits the plan’s clamp defect, and the ordered-pin/glyph figures are consistent with the shipped catalogue (46, not the plan’s stale 35). |
| Glyph counts | 46 controls / 124 assets | **Corroborated**: 46 catalogue entries, 46 `getImage="GetGlyph"` uses, 124 = 46×2 + 10×2 + 6×2. |

---

## 10. Residual risk — what only Excel can prove

Ranked by user impact:

1. **The custom UI still loads with two `gallery` elements.** If Excel rejects the element, the
   whole tab can disappear. No offline gate covers this.
2. **Both split menus open and show the selected item.** A gallery that renders empty makes preset
   selection unavailable; the form primaries remain the fallback.
3. **The theme split's arrow opens its one-row menu and the row opens the same dialog.**
4. **The Page setup form opens modally from all four entry points on the ribbon thread**, and OK
   writes once. A form that fails to show would leave Custom unreachable.
5. **A refused write repaints the ribbon from the stored values** (the refusal path is only
   visible in the host because it depends on the writer).
6. **The Chart group height at 1366 / 1920 / 2560 px** with three large rows, and the tab width
   with the two vertical columns.
7. **`lblSize` / `lblMargin` captions re-query after a preset change.** A stale caption would show
   the previous value while the menu is closed.

The only automated gate not run here is `verify.ps1` (clean-tree, branch-final) and
`verify-office.ps1` (live host); both were correctly reported as not run.

---

## Questions

- Why does the STATUS entry carry 1,157 as well as 1,148? Default assumption: 1,157 is the
  pre-retirement run and should be labelled or removed.
- Should the Custom gallery items preselect Custom in the form (finding 5)? Default assumption:
  yes; it is what the item promises, and it is a one-flag change.

NEXT: code mode applies the three documentation corrections (findings 2–4), then finding 1 and,
at the owner's discretion, finding 5; this mode re-reviews the diff. Architect mode is not needed:
the design decisions are already recorded.
