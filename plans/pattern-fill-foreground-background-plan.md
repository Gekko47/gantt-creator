# Pattern fill: foreground + background — implementation plan (rev 2)

Status: proposed, awaiting owner approval. Schema-affecting: workbook schema 30 → 31, no
migration (ADR-0029 D6). Decision record:
[ADR-0077](../docs/adr/0077-pattern-fill-foreground-and-background.md).

Rev 2 folds in the code-impact review: the snapshot null-omit blocker, the empty-background
default, the per-style/per-row scope, append-last constructors, the exact config-catalogue
indices, PowerPoint and delta-cache parity, resolver/validation threading, the contrast check,
and the pattern density/thickness requirement.

## Model

- **Solid fill:** one colour = `FillColour`.
- **Pattern (hatch) fill:** `FillColour` = foreground (hatch lines) + `HatchBackgroundColour`
  = background. Excel `ForeColor` = foreground, `BackColor` = background. Raster fills the
  area with the background, then draws the hatch in the foreground.
- **Empty background on a hatched style resolves to white at scene build.** Both renderers
  then agree; a solid style ignores the background. This closes the "transparent vs host
  default" divergence (same bug class as the original defect).
- Renderers stay consumers: the scene carries both colours.

## Scope

- Per-style for this change: the built-in presets (procurement) and custom styles expose
  foreground + background in the Theme dialog.
- Per-row foreground/background overrides are deferred (would add `tblGanttData` columns,
  ribbon colour controls, and validator capability changes). The owner should confirm
  per-style is the intent of "procurement bars need an option".

## Schema (v31)

- `tblGanttStyles` gains `HatchBackgroundColour` appended **last**, so no existing index
  moves ([`GanttCatalogues.cs:107`](../src/GanttCreator.Core/GanttCatalogues.cs:107)).
- `CurrentSchemaVersion` 30 → 31 ([`GanttSchemaVersion.cs:305`](../src/GanttCreator.Core/GanttSchemaVersion.cs:305)) with a version note.
- Catalogue hash includes the preset background ([`GanttCatalogues.cs:887`](../src/GanttCreator.Core/GanttCatalogues.cs:887)).
- Existing workbooks: the reader short-circuits a version mismatch to `CatalogueHashMismatch`
  ([`ExcelConfigCatalogueReader.cs:899`](../src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:899)); the remedy is Fix (no migration). State "run Fix" in STATUS and the release note.

## Snapshot safety (was the P0)

- `SceneSnapshot.StyleDocument` ([`SceneSnapshot.cs:404`](../src/GanttCreator.Core/Scene/SceneSnapshot.cs:404)) gains the background with
  `[JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]`, mirroring `LeftInsetPt`
  ([`SceneSnapshot.cs:378`](../src/GanttCreator.Core/Scene/SceneSnapshot.cs:378)). The
  serializer has no global null-omit ([`SceneSnapshot.cs:9`](../src/GanttCreator.Core/Scene/SceneSnapshot.cs:9)), so without the
  attribute every style would gain `"HatchBackgroundColour":null` and rewrite the committed
  `reference-scene.json`.
- `FromStyle` ([`SceneSnapshot.cs:278`](../src/GanttCreator.Core/Scene/SceneSnapshot.cs:278)) parses the new colour through `ParseColour`.
- Tests: a hatched style round-trips the background; a non-hatched style serialises
  byte-identically to today; `tests/golden/scene/reference-scene.json` is unchanged.

## Constructors (was a P1)

- `GanttStylePreset` ([`GanttCatalogueTokens.cs:305`](../src/GanttCreator.Core/GanttCatalogueTokens.cs:305)) and `GanttStyleDefinition`
  ([`GanttStyleRegistry.cs:37`](../src/GanttCreator.Core/GanttStyleRegistry.cs:37)) append
  `string? hatchBackgroundColour = null` **last** (after `StrokeDash`), so the ~36 positional
  `new GanttStyleDefinition(...)` and 4 `new GanttStylePreset(...)` test sites compile
  unchanged. Update the `Preset(...)` helper ([`GanttCatalogues.cs:628`](../src/GanttCreator.Core/GanttCatalogues.cs:628)).
- Validate with the existing `ValidateOptionalColour`.

## Impact by project

### Core
- `GanttStylePreset` / `GanttStyleDefinition` / `GanttCatalogues` / `Preset(...)`: new property, validation, header, hash.
- Procurement presets: background `#FFFFFF`.
- `GanttStyleResolver`: `StyleBase` ([`GanttStyleResolution.cs:196`](../src/GanttCreator.Core/GanttStyleResolution.cs:196)) and `GanttResolvedStyle` ctor ([`:15`](../src/GanttCreator.Core/GanttStyleResolution.cs:15)) carry the background.
- `SceneStyle` ([`SceneStyle.cs:24`](../src/GanttCreator.Core/Scene/SceneStyle.cs:24)): add `HatchBackgroundColour`.
- `SceneBuilder`: set the scene background from the resolved style; empty → white for a hatch ([`SceneBuilder.cs:1682`](../src/GanttCreator.Core/Scene/SceneBuilder.cs:1682)).
- `SceneSnapshot`: `ToStyle` / `FromStyle` / `StyleDocument` (null-omit for non-hatched).
- `ThemeEditRequest`: `CustomStyleEdit` ([`ThemeEditRequest.cs:98`](../src/GanttCreator.Core/ThemeEditRequest.cs:98)), `CustomStyleDef` ([`:131`](../src/GanttCreator.Core/ThemeEditRequest.cs:131)), `ThemeStyleEdit`, and `TryValidate` ([`:225`](../src/GanttCreator.Core/ThemeEditRequest.cs:225)) carry/validate the background.
- `GanttStyleRegistry.ValidateFormatting` ([`:68`](../src/GanttCreator.Core/GanttStyleRegistry.cs:68)) validates the colour. `HasFormatting` ([`:60`](../src/GanttCreator.Core/GanttStyleRegistry.cs:60)) is `DefaultLabelPosition is not null`, unaffected.
- Contrast: for a hatched style measure text against the background, not `FillColour` ([`ThemeEditRequest.cs:489`](../src/GanttCreator.Core/ThemeEditRequest.cs:489)).
- `GanttSchemaVersion`: bump + note.

### Office
- `OfficeShapeRequest` ([`IShapeWritePort.cs:63`](../src/GanttCreator.Office/IShapeWritePort.cs:63)): add `ColourHex? HatchBackgroundColour`.
- `SceneShapeRenderer` ([`:247`](../src/GanttCreator.Office/SceneShapeRenderer.cs:247), `:425`): carry on rect/polygon.
- `OfficeStyleMapper` ([`:74`](../src/GanttCreator.Office/OfficeStyleMapper.cs:74)): pattern foreground = `FillColour`, background = request background; solid unchanged; an undefined hatch still reaches `MapHatchPattern` and throws.
- `ExcelShapeWriter.Appearance`: `StyleMatches` compares `BackColor` ([`:98`](../src/GanttCreator.Office/ExcelShapeWriter.Appearance.cs:98)); `ApplyStyleCore` writes it ([`:179`](../src/GanttCreator.Office/ExcelShapeWriter.Appearance.cs:179)).
- `StyleGroupKey` ([`ExcelShapeWriter.cs:208`](../src/GanttCreator.Office/ExcelShapeWriter.cs:208)) and `ShapeDeltaCache` ([`:94`](../src/GanttCreator.Office/ShapeDeltaCache.cs:94)) include the background; a background-only change must re-write/regroup.
- `ExcelConfigCatalogueReader`: add the new column to colour columns `{2,3,7,15}` ([`:409`](../src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:409)); projection row[15] into the definition ([`:551`](../src/GanttCreator.Office/ExcelConfigCatalogueReader.cs:551)); `numberColumns` unchanged (`[5,6,8,9,10]`, background is a colour); capability `11+` and dash `14` unchanged; keep the exact-match `textCells` as is.
- `ExcelConfigCatalogueWriter`: preset row ([`:923`](../src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:923)) and custom row ([`:1015`](../src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:1015)) include the column; `ReadUserStyleRows` preserves/defaults row[15] ([`:1319`](../src/GanttCreator.Office/ExcelConfigCatalogueWriter.cs:1319)).
- PowerPoint: `ppPasteShape` must carry `BackColor`; verify the returned shape range, never a non-throwing call.

### Raster
- `SceneRasterRenderer` ([`:230`](../src/GanttCreator.Raster/SceneRasterRenderer.cs:230), `:303`): paint the scene background, then hatch in the foreground (replace the temporary `_hatchBackground` white constant). `HatchPatternPainter` unchanged.
- Pattern golden `category-3-patterns`: its fixture carries the hatch colour in `FillColour`; regenerate bgra/png (json unchanged) as a dedicated reviewed change.

### AddIn (Theme dialog)
- `ThemeSettingsForm`: `CustomStyleState` ([`:22`](../src/GanttCreator.AddIn/ThemeSettingsForm.cs:22)), `EntityStyleColours` ([`:54`](../src/GanttCreator.AddIn/ThemeSettingsForm.cs:54)); entity Fill group ([`:663`](../src/GanttCreator.AddIn/ThemeSettingsForm.cs:663)) and custom Fill group ([`:1750`](../src/GanttCreator.AddIn/ThemeSettingsForm.cs:1750)) gain a Background colour row, enabled only when a hatch is chosen; `ShowEntityStyle` ([`:1019`](../src/GanttCreator.AddIn/ThemeSettingsForm.cs:1019)), `CaptureSelectedEntityColours` ([`:1092`](../src/GanttCreator.AddIn/ThemeSettingsForm.cs:1092)), `LoadCustomStyleIntoEditorCore` ([`:2087`](../src/GanttCreator.AddIn/ThemeSettingsForm.cs:2087)), `SyncSelectedCustomStyleState` ([`:2564`](../src/GanttCreator.AddIn/ThemeSettingsForm.cs:2564)), and the OK mapping ([`:2846`](../src/GanttCreator.AddIn/ThemeSettingsForm.cs:2846), `:2910`, `:3018`) carry it.
- `ThemeEditRequestFactory` ([`:34`](../src/GanttCreator.AddIn/ThemeEditRequestFactory.cs:34)) maps it.
- The Entity styles tab already shows the Fill control for procurement ([`:1029`](../src/GanttCreator.AddIn/ThemeSettingsForm.cs:1029)), so "Fill" is the foreground there; the new row is the background.

### Docs
- ADR-0077 (delete the withdrawn stub; one ADR-0077 remains); entity guide §18 + colour-token table + schema note; `docs/02-ARCHITECTURE` worksheet columns; `docs/03-ROADMAP` schema row if required; `STATUS`.

## Pattern density and line thickness parity

Requirement: the PNG hatch must match the density (pitch) and line thickness of the pattern
fill shown in the Excel shape plot.

Current reality: Excel draws the native `msoPattern*` diagonals, whose pitch and line width
the host fixes and `HatchPitchPt`/`HatchLinePt` do not control (entity guide §18; the painter
records the deviation at [`HatchPatternPainter.cs:13`](../src/GanttCreator.Raster/HatchPatternPainter.cs:13);
the writer calls `Patterned` at [`ExcelShapeWriter.Appearance.cs:213`](../src/GanttCreator.Office/ExcelShapeWriter.Appearance.cs:213)).

Two routes, a product decision:
- **R1 — the guide's fallback.** Emit editable clipped hatch lines as group children in Excel
  and export at `HatchPitchPt`/`HatchLinePt`; the PNG uses the same parameters, so pitch and
  thickness match by construction. Cost: many line shapes per bar (a 300 pt span at 4 pt
  pitch is ~100 lines), COM shape count and refresh time, PowerPoint paste of a line group,
  delta-cache/grouping changes.
- **R2 — emulate the host.** Keep the native pattern and tune the raster to the host
  pattern's measured geometry. Needs a live probe of each pattern per Excel build; DPI and
  version fragile; not verifiable host-free.

Spike first: measure each native pattern's on-screen pitch/thickness, and the shape count and
refresh cost of the R1 line set on a representative workbook. Neither route ships without
it. If R1 wins it is implemented after the null-omit fix, and its scene primitives make the
scene-golden change a separate, reviewed commit.

## Commit slices

1. `docs:` ADR-0077 (final) + entity guide §18 + colour table + schema note + docs/02; delete the withdrawn 0077 stub.
2. `feat(core):` property through preset/definition/resolver/scene/snapshot with the null-omit; schema 31 + hash; Core tests written red then green.
3. `feat(office):` request/renderer/mapper/writer readback + delta cache + config reader/writer column; Office tests; PowerPoint `BackColor` check.
4. `feat(addin):` Theme dialog foreground/background for entity and custom styles, enabled for a hatch; factory + validation; AddIn tests.
5. `feat(raster):` paint background then foreground; regenerate the category-3 golden (dedicated, reviewed); Raster tests.
6. `feat(office):` density/thickness parity (R1 or R2), gated on the live spike; parity test measuring Excel shape vs PNG.
7. `chore:` STATUS + gates.

## Tests (minimum)

- Core: preset/definition validation (bad, valid white, empty); resolver carries the background; scene rect carries foreground + background; empty background → white for a hatch; snapshot round-trip and byte-identical non-hatched JSON; catalogue hash moves; schema 31.
- Office: mapper roles (hatched) and solid unchanged; writer writes `BackColor`; `StyleMatches` no churn; a background-only change re-writes and regroups; config reader projects the column; config writer round-trips preset and custom rows; invalid hatch still throws; config header/row-count assertions updated.
- AddIn: the dialog exposes Background and enables it only for a hatch; the edit request and factory carry it; contrast uses the background for a hatched style.
- Raster: rect/polygon paint background then foreground; empty background renders white; golden update; parity (route-dependent).
- Architecture: no boundary violation.

## Gates

- Targeted per project → `verify-quick.ps1` → `verify.ps1` → `verify-office.ps1` (live Excel + PNG + PowerPoint paste).
- Golden `category-3` (and any scene golden) reviewed, with the stated reason, in its own commit.

## Risks / open items

- Schema 31 forces Fix on existing workbooks; document it.
- The snapshot null-omit must hold or the committed scene JSON rewrites; pin it with a test.
- Per-row overrides are deferred; confirm scope.
- Density/thickness parity route is pending the live spike; `HatchPitchPt`/`HatchLinePt` are unapproved defaults.
- PowerPoint must preserve `BackColor` and a line group if R1 is chosen; verify, do not trust.
- Contrast for hatched styles must measure the background, not the hatch foreground.
