# Revision 5 review — ribbon icon neutral-first colour ruling

**VERDICT: Approve with changes.** Increment 1 (the style indicator) can start now. Increment 2 (the colour commit) must not start until blocking findings 1-5 are closed in the plan.

**SCOPE:** R5.0-R5.12 at [`plans/RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md`](RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1213) and the supersession register (R5.10) against Revision 4 at the same file, lines 807-1212. Evidence read: [`scripts/ribbon-glyph-manifest.json`](../scripts/ribbon-glyph-manifest.json:1), [`scripts/gen-ribbon-glyphs.ps1`](../scripts/gen-ribbon-glyphs.ps1:85), [`scripts/check-ribbon-glyphs.ps1`](../scripts/check-ribbon-glyphs.ps1:72), [`src/GanttCreator.AddIn/RibbonResources/Ribbon.xml`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:182), [`tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs`](../tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs:320), [`tests/GanttCreator.AddIn.Tests/RibbonCallbackSignatureTests.cs`](../tests/GanttCreator.AddIn.Tests/RibbonCallbackSignatureTests.cs:45), [`docs/adr/0063-ribbon-glyph-palette-and-office-theme-probe.md`](../docs/adr/0063-ribbon-glyph-palette-and-office-theme-probe.md:19), [`docs/02-ARCHITECTURE.md`](../docs/02-ARCHITECTURE.md:312), [`scripts/verify.ps1`](../scripts/verify.ps1:171), [`scripts/verify-quick.ps1`](../scripts/verify-quick.ps1:111). Not run: `verify.ps1` (excluded by the instruction), build and tests (no code changes in scope). The Microsoft Learn MCP is not available in this session, so the RibbonX documentation leg is unverified here and is named as such.

**COUNTS:** 0 blockers (P0), 5 high (P1), 6 medium (P2), 5 low (P3).

**TOP RISK:** Every contrast number in the gate rests on two ribbon background hexes that the plan asserts but never sources.

## Findings

| # | Severity | Where | Issue |
|---|---|---|---|
| 1 | P1 blocking | R4.1.2:845, R5.1.2:1250 | `#F3F2F1` and `#333333` are asserted as the Office ribbon backgrounds with no citation. |
| 2 | P1 blocking | R5.2.1:1263, R5.10:1547 | The plan adds 5 accent roles and 82 accent assets, contradicting ADR-0063 D1 "Neutral values only, no accent colour", and never amends it. |
| 3 | P1 blocking | R5.3:1286, R5.11.3:1570, R5.12.1:1581 | The 2.9:1 floor is calibrated to one measured value (Punch 2.99). It is a waiver, not an engineering threshold. |
| 4 | P1 blocking | R5.0:1232, R5.3:1288, R5.8:1510 | R2 (ink separation) is claimed as a gate rule and as N1's carrier, but no implementation delta creates it and the shipped gate has no such check. |
| 5 | P1 blocking | R5.5.2:1417, R5.8:1522 | Rule 5 requires a non-empty system `reason`. All 14 are empty today, and no delta authors or checks them. |
| 6 | P2 | R5.3:1290 | "the four two-tone roles" — there are three (general, affirmative, critical). |
| 7 | P2 | R5.3:1286 | "For each palette and each declared ink" can be read as a cross-product, which would reject four legitimate roles. |
| 8 | P2 | R5.8.1:1476, R5.8.1:1482 | The sample carries `"systemCategory": null` on a general asset, while the text says the field is present only on the 14 system assets. |
| 9 | P3 | R5.8:1511 | The `$requiredFields` delta says "drop `primaryRole` singular" but the field that is singular is `accentRole`; the sample keeps `primaryRole`. |
| 10 | P2 | R5.8:1522, R5.10:1547 | "the three new-at-16 lists" then lists six; the `validate` and `repair` accent-index changes versus R4.4.1 have no register row. |
| 11 | P2 | R5.10:1547, R5.12:1591 | The register misses R4.2.3's "only mono glyphs are the 14 system" (the two solids break it) and R4.4.4's docs delta; `docs/02-ARCHITECTURE.md` still describes the shipped Kroll model. |
| 12 | P3 | R5.12.1:1578 | No `docs/work-items/R5.29-*.md` exists, although the plan names R5.29 as the work item. |
| 13 | P3 | R5.7:1450-1452 | Citation precision: 99 is pinned at `RibbonLayoutContractTests.cs:342`, not :434; 13 at :591, not :437. Values are correct. |
| 14 | P2 | R5.3.2:1316 | `splitter` is 8 of 11 accent items. The plan cites the ratio but gives no reason or bound, so "neutral-first" is not demonstrated for that icon. |
| 15 | P3 | R5.0:1235 | N4 says "exactly two single-hue icons". Sixteen single pairs exist (14 neutral system + 2 solids). |
| 16 | P3 | R5.8.1:1465 | The v3 schema example omits `channelTolerance`, which the gate still requires ([`check-ribbon-glyphs.ps1:695`](../scripts/check-ribbon-glyphs.ps1:695)). |

## Detail — blocking findings

### 1. The ribbon background hexes have no source (P1)

**Where:** [`RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:845`](RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:845) (R4.1.2), repeated at [`RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1250`](RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1250) (R5.1.2).

**What happens:** The plan states light `#F3F2F1` ("the Office light command surface") and dark `#333333` ("the Dark Gray ribbon"). It calls them "stated inputs to the rule, not sampled from a screenshot". No Microsoft citation is given.

**Why it matters:** Every number in R5.1.2 and R5.3.1 is computed against these two hexes. If the light surface is `#FFFFFF`, Punch measures 3.34:1 and the whole 2.99 problem disappears. If it is any surface darker than `#F3F2F1`, Punch falls further below 3:1. The gate would be measuring a surface nobody has confirmed.

**Proof:** I searched `docs/` for `F3F2F1` and `333333` and found nothing. [ADR-0063](../docs/adr/0063-ribbon-glyph-palette-and-office-theme-probe.md:19) records the palette policy and the theme registry probe, but it names no hex and no contrast value. The only other occurrence of the neutral contrast is a comment in [`gen-ribbon-glyphs.ps1:91`](../scripts/gen-ribbon-glyphs.ps1:91) ("13:1 on the light ribbon and 11:1 on Dark Gray/Black"), which cites ADR-0063, and ADR-0063 does not contain it. So R5.1.1's claim that "they are the values ADR-0063 already measured" ([`RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1244`](RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1244)) is not supported by ADR-0063.

The values are plausible: `#F3F2F1` is the Office UI Fabric `neutralLighter` token and `#333333` is the Dark Gray chrome. Plausible is not sourced. I could not fetch Microsoft documentation in this session because the Microsoft Learn MCP is not exposed here, so I am labelling this unverified rather than false.

**Fix:** Add one of two citations to R4.1.2 and R5.1.2:
- a Microsoft primary source that names the ribbon/command-surface colours per Office theme, with the Office version; or
- a recorded live sample: theme name, Office build, sampled element, method, and the measured hex. A screenshot is not proof, by the plan's own rule.

State the theme names in scope (Colorful, White, Light Gray, Dark Gray, Black). ADR-0063 already observes the theme ids 3, 4, 5, 7.

### 2. ADR-0063 D1 says "no accent colour" and is not amended (P1)

**Where:** [ADR-0063](../docs/adr/0063-ribbon-glyph-palette-and-office-theme-probe.md:21) D1: "Neutral values only, no accent colour, so a glyph never competes with an Office accent or a chart token." Contrast with [`RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1263`](RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1263) and the register at [`RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1547`](RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1547).

**What happens:** R5 puts a chromatic accent on 31 slugs (45 pairs) and a chromatic primary on two. That directly reverses the accepted ADR's D1.

**Why it matters:** The repository's source-of-truth order puts accepted ADRs above the roadmap and above existing code (`AGENTS.md`, "Source-of-truth order", item 4). R5.10 itemises the R4 statements it supersedes, but nothing in R5 mentions ADR-0063 D1. A reviewer or a future agent reading the ADR will conclude the accent set is forbidden. Revision 4 already made the same silent override; R5 inherits it.

**Proof:** ADR-0063 lines 21 and 33 both state the neutral-only rule. R5.10 has 18 rows and none names ADR-0063. R5.12.1 lists five decisions and none is an ADR amendment.

**Fix:** Add a decision to R5.12.1: "Amend ADR-0063 D1: the product set carries one declared accent per icon under the R0-R3 rule; the system set stays neutral." Add the ADR edit to the increment-2 scope. If the owner does not want to amend the ADR, the accents must be withdrawn. There is no third option.

### 3. The 2.9 floor is reverse-engineered to pass Punch (P1)

**Where:** [`RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1286`](RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1286) (R1), [`RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1570`](RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1570) (R5.11.3), [`RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1581`](RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1581) (decision 4).

**What happens:** The rule is "`CR >= 2.9`", and the plan states the basis openly: "the highest 0.1 step below the weakest approved accent (Punch, 2.99), the same construction R4 used for 2.4". Punch measures 2.987, so the margin is 0.087, and the margin under WCAG 1.4.11's 3:1 is 0.013.

**Why it matters:** A threshold defined as "just below the value I want to admit" is not a threshold. It admits every future ink down to 2.9, which is 0.1 below the WCAG floor for non-text content. The disclosure makes it honest in process, not principled in result. The owner said "readable contrast is key"; a gate that institutionalises a sub-WCAG floor works against that sentence.

**Proof:** Recompute: `(0.8891+0.05)/(0.2644+0.05) = 2.987`. The plan's own alternative, `#D95C52`, recomputes to 3.352 against `#F3F2F1`, which is what the plan says (3.35). So the correction costs one hex and no new measurement.

**Fix (pick one, and record it as the decision, not as a floor):**
- **Recommended:** R1 is `3.0`, the light Punch member becomes `#D95C52` (3.35), and the 2.9 discussion is deleted. Update the manifest example, the R5.3.1 red rows, and the self-tests.
- Or keep `#E2665C` and name the rule "R1 = 3.0, with waiver W1 for Punch at 2.99". W1 applies to one role on one palette and cannot be inherited by a new accent.

Do not leave a general 2.9 floor in place. The plan already computes the alternative correctly, so flip decision 4.

### 4. R2 is claimed but has no implementation (P1)

**Where:** [`RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1232`](RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1232) (N1 carried by "gate R0, R2"), [`RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1288`](RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1288) (R2 retained), [`RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1510`](RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1510) (new gate tests).

**What happens:** R2 requires `|L*(primary) - L*(accent)| >= 15` when either role is neutral. The R5.8 delta lists seven new gate functions and does not include an R2 test. The shipped gate has no luminance or L* code at all: [`check-ribbon-glyphs.ps1:142`](../scripts/check-ribbon-glyphs.ps1:142) through line 220 is the only declared-ink check, and it tests roles and hexes, not separation.

**Why it matters:** The plan says N1 depends on R2. If the implementer follows R5.8, the gate ships without R2, and the plan's traceability table is wrong. R4.4.2 had a `Test-InkSeparation`; R5 dropped it from the list without saying so.

**Proof:** Recompute the minimum: blue on light, `30.2 - 11.8 = 18.4`, margin 3.4 over 15. The rule would pass. The issue is enforcement, not arithmetic.

**Fix:** Either add `Test-InkSeparation` to the R5.8 delta with the two positive tests R4.4.2 specified (a 10-unit gap fails, a 40-unit gap passes), or delete R2 and change N1's carrier to "gate R0 `Test-NeutralRamp`". N1 is about the primary mass being neutral; R2 is about the accent being a tonal twin. They are different rules, and the current mapping conflates them. Recommended: keep R2, add the test, and fix N1 to name R0.

### 5. The system `reason` rule has no authoring step and no gate check (P1)

**Where:** [`RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1417`](RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1417) (rule 5), [`RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1522`](RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1522) (generator delta), [`RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1486`](RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1486) (refusal table).

**What happens:** Rule 5 says a system slug's `reason` must be non-empty and must name the geometry. Today all 14 system entries carry `"reason": ""` in the manifest (checked: `column-visible`, `warnings`, `promote`, `calendar`), and the generator's `$ink` entries carry `Reason = ''` ([`gen-ribbon-glyphs.ps1:586`](../scripts/gen-ribbon-glyphs.ps1:586) onward). The R5.8 `$ink` delta does not add reasons, and the refusal table has no "system reason missing" row.

**Why it matters:** As specified, implementing R5.5.2 rule 5 makes the gate fail on 28 assets, or the implementer silently skips it and the rule is decorative. The user asked whether a new icon can drift; an unenforced rule cannot stop drift.

**Proof:** The manifest entries above show empty reasons. `$requiredFields` ([`check-ribbon-glyphs.ps1:705`](../scripts/check-ribbon-glyphs.ps1:705)) does not require reason content, only field presence.

**Fix:** Add to the `$ink` delta: "write the 14 system reasons, each naming the state-carrying geometry". Add `Test-SystemReason` (non-empty, and for `state` slugs names one of tick/dash/shackle) with a self-test that an empty reason fails. If the owner does not want the rule, delete rule 5 rather than leave it unenforced.

## Detail — non-blocking findings

### 6. "the four two-tone roles" (P2)
[`RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1290`](RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1290). The roles are general, affirmative, critical (three two-tone), system, solid-affirmative, solid-destructive. R0's enum at line 1284 lists six roles and three are not two-tone. An implementer encoding "four" cannot satisfy the table. Change to "exactly 1 for the three two-tone roles".

### 7. R1 scope is ambiguous (P2)
[`RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1286`](RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1286). Read as "test every role against both backgrounds", R1 rejects `#46B56A` on light (2.325), `#215732` on dark (1.488), `#4C9FC8` on light (2.645) and `#14487F` on dark (1.362) — four of the seven roles. The rule must say "each asset's declared inks against that asset's own palette", as the self-test at line 1512 implies.

### 8. `systemCategory` schema contradiction (P2)
The sample at [`RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1476`](RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1476) has `"systemCategory": null` on a general asset; line 1482 says the field is "present only on the 14 system assets". `$requiredFields` is a flat list applied to every asset, so the field must be present everywhere. Pick one: present on all assets (null for non-system), or a conditional required-field list. The first is simpler and is what the sample shows.

### 9. `$requiredFields` delta wording (P3)
[`RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1511`](RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1511) says drop "`primaryRole` singular". `primaryRole` is not singular; `accentRole` is. The sample keeps `primaryRole`, so the delta should read "drop `pair`, `accentRole`, `exception`, `excluded`".

### 10. Count errors in the `$ink` delta and missing register rows (P2)
Line 1522 says "the three new-at-16 lists" and then names six keys. It also changes `validate|16` from R4's `(1,2,3)` to `(4,5)` and `repair|32` from R4.4.1's `(2,3)` to `(2)`, and R4.4.1 is not in the register. The geometry confirms R5 is right: `validate` items 4 and 5 are the two ticks ([`gen-ribbon-glyphs.ps1:157`](../scripts/gen-ribbon-glyphs.ps1:157)), and `repair` item 2 is the handle after the split. R4.4.1's `(1,2,3)` would have coloured the list lines, not the checks. Add register rows so the correction is recorded, and fix "three" to "six".

### 11. Register gaps and the stale architecture paragraph (P2)
R4.2.3's "After this revision the only still-mono glyphs are the 14 system slugs" ([`RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1030`](RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1030)) is false under R5, which has 16 single pairs. R4.2.4's "every 32 px asset is TwoTone" is likewise superseded by the solids. Neither has a register row. Separately, [`docs/02-ARCHITECTURE.md:326`](../docs/02-ARCHITECTURE.md:326) still documents "the 28 approved 32 px pairs a two-tone Kroll ink ... exactly four written Punch-red exceptions ... `repair|32` is the one recorded single-colour exclusion". R5 has no docs delta. Add one: replace that paragraph in the colour commit, and register R4.4.4 as superseded (its "family rule" text is wrong under R5).

### 12. No R5.29 work item file (P3)
The plan names R5.29 at [`RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1226`](RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1226). A search of `docs/` and `docs/work-items/` finds no R5.29. Create the work item in increment 0, or the repository's first source of truth does not exist when the code starts.

### 13. Two line citations are off by a few hundred lines (P3)
R5.7 cites `RibbonLayoutContractTests.cs:434` for the 99 command ids (the assertion is at :342) and "the same pin" for 13 splits (the assertion is at :591). The values are correct; only the pointers are wrong. Fix so a reader lands on the assertion.

### 14. `splitter` is 8 of 11 accent items (P2)
[`RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1316`](RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1316) cites the ratio only as evidence that area is not a proxy. Under R5's own table, `splitter` keeps accent items `(1,2,3,4,5,9,10,11)` ([`gen-ribbon-glyphs.ps1:539`](../scripts/gen-ribbon-glyphs.ps1:539)), so 8 of its 11 strokes are blue and 3 are neutral. That is the one icon where the accent, by item count, is the majority. `theme-settings` is 4 of 5 items, but those four are filled circles of radius 0.5 on a 24 box ([`gen-ribbon-glyphs.ps1:294`](../scripts/gen-ribbon-glyphs.ps1:294)), so it is not area-dominant. State why `splitter`'s dashed runs are the secondary section, or reduce the list. Without that sentence, "neutral-first" has a visible counterexample.

### 15. N4 wording (P3)
[`RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1235`](RIBBON-ICON-AND-FORM-REFINEMENT-PLAN.md:1235) says "Exactly two single-hue icons". The 14 system icons are also single-hue (neutral). Say "exactly two single-chromatic-ink icons".

### 16. v3 schema example omits `channelTolerance` (P3)
The gate requires `manifest.channelTolerance -eq 12` ([`check-ribbon-glyphs.ps1:695`](../scripts/check-ribbon-glyphs.ps1:695)), and the generator emits it ([`gen-ribbon-glyphs.ps1:866`](../scripts/gen-ribbon-glyphs.ps1:866)). The v3 example at line 1465 does not show it. Add it so the schema is complete.

## Recomputed contrast table

Formula: WCAG 2.1 relative luminance, `c/12.92` below 0.03928, else `((c+0.055)/1.055)^2.4`, `Y = 0.2126R + 0.7152G + 0.0722B`. `CR = (max+0.05)/(min+0.05)`. Computed with PowerShell, not copied from the plan.

| Pair | Plan | Recomputed | Verdict |
|---|---|---|---|
| `#1F1F1F` on `#F3F2F1` | 14.74 | **14.742** | matches |
| `#F2F2F2` on `#333333` (dark neutral) | 11.29 | **11.286** | matches |
| `#14487F` on `#F3F2F1` | 8.30 | **8.299** | matches |
| `#14487F` on `#333333` | 1.36 | **1.362** | matches |
| `#4C9FC8` on `#F3F2F1` | 2.65 | **2.645** | matches |
| `#4C9FC8` on `#333333` | 4.27 | **4.272** | matches |
| `#215732` on `#F3F2F1` | 7.59 | **7.592** | matches |
| `#215732` on `#333333` | 1.49 | **1.488** | matches |
| `#46B56A` on `#F3F2F1` | not quoted | **2.325** | below R1; used on dark only |
| `#46B56A` on `#333333` | 4.86 | **4.860** | matches |
| `#E2665C` on `#F3F2F1` | 2.99 | **2.987** | matches |
| `#E2665C` on `#333333` | 3.78 | **3.784** | matches |
| `#D95C52` on `#F3F2F1` (alternative red) | 3.35 | **3.352** | matches |
| `#1F1F1F` on `#333333` (cross-ribbon) | 1.30 | **1.304** | matches |
| `#F2F2F2` on `#F3F2F1` (cross-ribbon) | 1.00 | **0.999** | matches |
| `#1F1F1F` on `#F2F2F2` (cross-neutral) | 14.72 | **14.723** | matches |
| `#43B049` on `#F3F2F1` (retired Kroll Green) | 2.49 | **2.489** | matches |
| `#C4D600` on `#F3F2F1` (retired Lime) | 1.45 | **1.449** | matches |

Y and L* values also reproduce, with three last-digit differences:

| Colour | Plan Y | Recomputed Y | Plan L* | Recomputed L* |
|---|---|---|---|---|
| `#F3F2F1` | 0.8891 | 0.8891 | — | — |
| `#333333` | 0.0331 | 0.0331 | — | — |
| `#1F1F1F` | 0.0137 | 0.0137 | 11.8 | 11.8 |
| `#F2F2F2` | 0.8879 | 0.8879 | 95.5 | 95.5 |
| `#14487F` | 0.0631 | 0.0632 | 30.2 | 30.2 |
| `#4C9FC8` | 0.3050 | 0.3050 | 62.1 | 62.1 |
| `#215732` | 0.0737 | 0.0737 | 32.6 | 32.6 |
| `#46B56A` | 0.3539 | 0.3539 | 66.0 | **66.1** |
| `#E2665C` | 0.2645 | **0.2644** | 58.5 | 58.5 |

Consequence: the green dark delta is `95.5 - 66.1 = 29.4`, not 29.5. Still 14.4 above the R2 floor; no verdict changes. The last-digit differences are rounding, not errors.

## Claims verified true

- **Asset arithmetic.** The manifest has 114 assets, 47 slugs and 57 `slug|size` pairs. 56 two-tone assets = 28 shipped pairs; 58 single assets = 29 shipped pairs (28 at 16 px plus `repair|32`). R5's target of 41 two-tone pairs (82 assets) and 16 single pairs (32 assets) sums to 114.
- **The R5.4.1 table.** 28 general slugs / 36 pairs, 1 affirmative / 1, 2 critical / 4, 1 solid-affirmative / 1, 1 solid-destructive / 1, 14 system / 14. Total 47 slugs, 57 pairs. Every general row has one blue accent; the affirmative row one green; the critical rows one red; the system rows none; the solids none. No icon has more than one accent.
- **The 14 system slugs.** The list at lines 1404-1407 matches the 28 16 px assets in the manifest, and the five-rule membership test is closed both ways. 14 slugs x 2 palettes = 28 assets, which is the claimed byte-identical set.
- **86/28.** 114 - 28 = 86. Every non-system asset changes ink, including `repair|32` (gains accent item 2 after the split) and `remove|32` (loses accents 4,5). No asset is added or deleted.
- **`-Verify` messages.** The generator's failure string is `verify: {0} asset(s) are not byte-identical` ([`gen-ribbon-glyphs.ps1:856`](../scripts/gen-ribbon-glyphs.ps1:856)), and the success string is `verify: {0}/{0} byte-identical` ([`gen-ribbon-glyphs.ps1:860`](../scripts/gen-ribbon-glyphs.ps1:860)). Before regeneration, exactly 86 committed hashes differ, so the plan's two messages are the ones the code prints.
- **Determinism is not weakened.** The write and manifest order is still the ordinal sort at [`gen-ribbon-glyphs.ps1:766`](../scripts/gen-ribbon-glyphs.ps1:766). `verify.ps1:172` still runs `-Verify`, and `verify-quick.ps1:112` still runs the gate. R5 changes neither.
- **Generator anchors.** `$inkRoles` at :92, `$pairings` at :107, `$ink` at :523, `$inkProblems` at :742, the manifest emit at :792 and :864, and `version = 1` at :865 all match the plan's citations.
- **Gate anchors.** `$manifestVersion` :72, `$approvedRoles` :78, `$approvedTwoTonePairs` :90, `$exceptionKeys` :91, `$excludedKeys` :96, `$singleOnlySlugs` :97 (six slugs), `Test-DeclaredInk` :142, `Test-ExceptionSet` :222, the zero-length segment branch :292, `$requiredFields` :705 and the output line :821 all match. The output text is `OK: {controls} control(s) and {checked} glyph asset(s) ...`.
- **The manifest today** is `version: 1`, with `pair`, singular `accentRole`, `exception` and `excluded`. R4 was never implemented, so the 1 -> 3 jump is correct.
- **The indicator contract delta.** `RibbonLayoutContractTests.cs:342` pins 99 command ids; :437 pins 112 gate-map entries; :591 pins 13 splits; the `ExpectedOnActionNames` array has 46 entries; `ExpectedOnChangeNames` has 2; the XML has 8 groups and 0 galleries. `CommandElements` includes `toggleButton` (lines 320-327), so the 99 and 112 counts cannot move when 20 `button` elements become `toggleButton`. The distinct-`onAction` query is element-agnostic (lines 380-387), so 46 cannot move either. `button` elements today: 85; `toggleButton`: 7; both match R4.3.5 and give 65/27 after the change.
- **`toggleButton` + `getPressed` in a `menu`.** The plan's own citation is the OpenXML SDK `ToggleButtonRegular`/`ToggleButton.GetPressed` pages (R4.3.2, line 1074). I could not re-fetch them because the Microsoft Learn MCP is not available here. The stronger evidence is in the shipped document: five `toggleButton` elements are already children of `menu` with `getPressed` — `btnDurationCalendar` and `btnDurationWorking` ([`Ribbon.xml:327`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:327)), `btnToggleAutoRefresh` ([`Ribbon.xml:348`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:348)), and `btnExportPngTargetClipboard` / `btnExportPngTargetFile` ([`Ribbon.xml:406`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:406)). The host already accepts the pattern.
- **The callback arity.** `RibbonCallbackSignatureTests.cs:52` declares `getPressed` as `[IRibbonControl] -> bool`, and :73 declares `toggleButton` `onAction` as `[IRibbonControl, bool] -> void`. The rule resolver (:142-154) picks the rule by element name, so the 20 rows will require the two-argument `OnCustomStyleRowPick`. That is exactly R5.7's stated delta, and it is fail-closed.
- **The two solids.** `refresh-chart` has 4 items ([`gen-ribbon-glyphs.ps1:352`](../scripts/gen-ribbon-glyphs.ps1:352)); `remove` has 5 ([`gen-ribbon-glyphs.ps1:246`](../scripts/gen-ribbon-glyphs.ps1:246)). Both accent lists become `@()`. The zero-length segment branch ([`check-ribbon-glyphs.ps1:292`](../scripts/check-ribbon-glyphs.ps1:292)) proves every pixel is within tolerance of the one ink, so a hidden second ink fails the gate.
- **`#46B56A` is a genuine same-hue lift.** `#215732` hue 138.9 deg, saturation 0.62, V 0.341; `#46B56A` hue 139.5 deg, saturation 0.61, V 0.710. Kroll Green is 123.3 deg. The 16-degree gap is real, and the plan states it.
- **No Kroll Green or Lime survives in R5.4.1.** The table uses only `N`, `B`, `G`, `R`. The roles list keeps `kroll-blue`, `sky-blue`, `punch`, adds the two Forest roles, and deletes `kroll-green` and `lime-green`. The 34 -> 0 two-chromatic-pair claim also holds: R4's only two-chromatic family was general (26 slugs / 34 pairs).
- **The Punch exception change is coherent.** Four slugs in R4; three stay red (`remove` solid, `critical-span` and `critical-milestone` accents), and `send-to-powerpoint` returns to blue because a send is neither destructive nor critical. No non-destructive icon is left red without a reason. The exception set is replaced by a closed accent set, so `$exceptionKeys` and `Test-ExceptionSet` can be deleted.
- **The geometry matches the accent choices.** `critical-span` and `critical-milestone` item 4 is the diagonal `M6 20 18 4` ([`gen-ribbon-glyphs.ps1:215`](../scripts/gen-ribbon-glyphs.ps1:215), :221). `validate` items 4 and 5 are the two ticks, so R5's `(4,5)` is right and R4.4.1's `(1,2,3)` was wrong.
- **The gate is wired into both entry points.** `verify-quick.ps1:112` runs `check-ribbon-glyphs.ps1`; `verify.ps1:172` runs `gen-ribbon-glyphs.ps1 -Verify`.

## Claims verified false or unproven

| Claim | Where | Status |
|---|---|---|
| "they are the values ADR-0063 already measured" | R5.1.1:1244 | **False as attributed.** ADR-0063 records the palette policy and theme probe, not the neutral hexes or their contrast. The only recorded contrast is a generator comment. |
| The ribbon backgrounds are `#F3F2F1` / `#333333` | R4.1.2:845, R5.1.2:1250 | **Unproven.** Plausible (Fabric `neutralLighter` / Dark Gray), but no primary source in the repo, and Microsoft Learn is unavailable here. |
| "exactly 1 for the four two-tone roles" | R5.3:1290 | **False count.** Three two-tone roles. |
| "the three new-at-16 lists" | R5.8:1522 | **False count.** Six keys are listed. |
| `systemCategory` "present only on the 14 system assets" | R5.8.1:1482 | **Contradicts its own sample** at line 1476, which shows it null on a general asset. |
| "Exactly two single-hue icons" | R5.0:1235 | **False as stated.** 16 single pairs exist; the intended claim is two chromatic singles. |

## Gate rule implementability

The schema is generated, so every rule is implementable if the generator and gate change together. The plan states the schema change (v3, `role`, `accentRoles`, `accentHexes`, `systemCategory`).

| Rule | Implementable today? | Note |
|---|---|---|
| No role | Yes | `$inkProblems` exists at :742; add a `Role` membership check. |
| Missing ink entry | Yes | Already implemented at :743-747. |
| General with no accent | Yes | Needs the role -> required-accent map. Extend it to affirmative and critical; the table names only "general". |
| More than one accent | Only after the schema change | Today `accentRole` is a string, so "2 accents" is not representable. The plan changes it to `accentRoles`; say so as a schema change, and derive it per palette. |
| Accent outside the closed set | Yes | `$approvedRoles` at :78 is the closed set; the message format matches the existing label. |
| Neutral outside the ramp | Yes | Role -> expected primary map. Exempt the two solid roles; the plan says "first four roles". |
| System slug not on the allowlist | Yes | Mirror `Test-ExceptionSet` at :222. Needs the 14-slug list. |
| Solid slug not on the allowlist | Yes | Same exact-set pattern. |
| R2 separation | No | No delta and no existing code. See finding 4. |
| System reason non-empty | No | No delta and no check. See finding 5. |

## Questions

- **Light ribbon surface.** Is the light command surface `#F3F2F1` for the themes in scope, and where is that recorded? Default if silent: treat it as unverified and block increment 2 until a citation or live sample exists.
- **Punch or 3:1.** Does the owner want WCAG 3:1 with `#D95C52` at 3.35, or Punch at 2.987 under a named waiver? Default: adopt `#D95C52`, because it removes the only sub-3:1 ink and the plan already computes it correctly.
- **`splitter`.** Is the dashed run of `splitter` the declared secondary section? Default: keep it, but add the one-sentence reason so the icon is not the silent counterexample to neutral-first.

## Next

Increment 1 (the style indicator) is ready for code mode: the XML shape, the two callbacks, the test edits and the live-menu cases are evidenced and fail-closed. Increment 2 (the colour commit) returns to the owner and architect for findings 1-5: source the ribbon backgrounds, amend ADR-0063 D1, settle the 3:1 red, add the R2 and system-reason checks, then update [`docs/02-ARCHITECTURE.md`](../docs/02-ARCHITECTURE.md:326) in the same commit.
