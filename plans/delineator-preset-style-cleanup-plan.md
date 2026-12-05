# Delineator preset style cleanup — implementation plan

## Outcome

`Delineator` becomes a normal preset type, the same as `As-Planned Activity`. It renders from its catalogue preset `DefaultDelineator`, edited only in Theme settings. No custom style can be linked to it. The `AcceptsRowStyleKey` exception is deleted, together with the surfaces that had to remember it.

## Owner ruling

2026-12-05: a delineator has a preset, not a custom style. The earlier model (ADR-0049: style-key type, user-authored style) is rejected.

## Scope

In:

- The delineator model change (catalogue, definition, resolver, mutator, families, label positions, usability).
- The uniform resolver rule: only a type that requires a `StyleKey` honours the row's key.
- `IsStyleKeyUsable` narrowed to style-key types.
- One consolidated comment for the export/paste ordering rationale.
- Documentation: ADR, work item, STATUS, entity guide, `AGENTS.md`.

Out:

- The `SceneBuilder` silent fallback for `Splitter` / `Spacer` (deferred, see Phase D). It is a separate policy decision and a separate fixture change.
- Renderers, raster, PowerPoint, PNG.
- Any change to delineator geometry, label corners, z-order, or the `DelineatorLinePt` metric.

## Decisions already taken

- One flag, `RequiresStyleKey`, means "the row chooses the style". It is true only for `Custom Activity` and `Custom Milestone`.
- `AcceptsRowStyleKey` is deleted. It exists only for the delineator.
- Schema version moves 30 → 31. Catalogue contract metadata changed. No migration (ADR-0029 D6); Repair rewrites the catalogue.
- `UsedFallback` has no production reader. Only tests read it.

## Phase A — The model change (blocking)

### A1. Catalogue entry

File: `src/GanttCreator.Core/EntityTypeCatalog.cs`.

- `Delineator`: `requiresStyleKey: false`.
- Remove `acceptsRowStyleKey: false`.
- Keep `DefaultStyleKey = "DefaultDelineator"` and `EntityColourCapability.Stroke`.
- Delete the comment that explains the exception.

### A2. Delete the flag

File: `src/GanttCreator.Core/EntityTypeDefinition.cs`.

- Remove the `acceptsRowStyleKey` constructor parameter.
- Remove `AcceptsRowStyleKey = acceptsRowStyleKey ?? requiresStyleKey;`.
- Remove the property and its XML docs.

### A3. Uniform resolver rule

File: `src/GanttCreator.Core/GanttStyleResolution.cs`.

- In `TrySelect`, honour the row key only when `definition.RequiresStyleKey`.
- Delete `ownsOwnPreset`.
- Delete `keyIgnoredByDesign`; compute `usedFallback` once with the same rule. Recommended:

```csharp
bool keyIgnoredByDesign = !definition.RequiresStyleKey;
bool usedFallback = styleKey is not null
    && !keyIgnoredByDesign
    && !string.Equals(selected.StyleKey, styleKey, StringComparison.Ordinal);
```

- Update the class remarks: the three-path contract becomes "custom types honour the row key; every other type resolves its default".

Acceptance: the live path result is unchanged because `StyleKeyWritePlanner` already heals built-in rows. A test proves a built-in row with a foreign key renders its own preset even when the writer is skipped.

### A4. Style-key mutator

File: `src/GanttCreator.Office/ExcelStyleKeyMutator.cs`.

- Gate on `RequiresStyleKey: true` only.
- Update the comment: the delineator is refused because it is a preset type, like every other built-in type.

### A5. Style families

File: `src/GanttCreator.Core/GanttStyleFamilies.cs`.

- Remove `&& entry.Type != GanttEntityType.Delineator` from `BuildKeys`.
- Update the comment: the exclusion is now automatic.

### A6. Allowed label positions

File: `src/GanttCreator.Core/EntityTypeCatalog.cs`.

- Delete the `if (type == GanttEntityType.Delineator)` intersect block in `GetAllowedLabelPositions`.
- Update the method remarks: only `RequiresStyleKey` types resolve from the registry.

The delineator now uses its catalogue corner set, which is what the scene draws.

### A7. Style-key usability

File: `src/GanttCreator.Core/EntityTypeCatalog.cs`.

- Add after the definition lookup:

```csharp
if (!definition.RequiresStyleKey)
{
    return false;   // the row's key is never honoured for this type
}
```

- Delete the delineator arm in the return expression.
- Update the remarks: the method answers only for the types that accept a row key.

### A8. Schema version

File: `src/GanttCreator.Core/GanttSchemaVersion.cs`.

- `CurrentSchemaVersion` 30 → 31.
- Add a remark: the delineator's required-style flag changed; Repair rewrites the catalogue; no migration.

### A9. Tests

Update:

- `tests/GanttCreator.Core.Tests/EntityTypeCatalogTests.cs` — the "custom delineator style cannot widen" fact becomes "a delineator ignores a row style key". Pass a style that omits `TopLeft`; assert `TopLeft` is still offered.
- `tests/GanttCreator.Core.Tests/GanttRowValidatorTests.cs` — the delineator/widen fact keeps its rejection but add the counterweight: a row naming a style that omits a corner still accepts that corner.
- `tests/GanttCreator.Core.Tests/EntityTypeTransitionTests.cs` — the neutral-style fact: `IsStyleKeyUsable(Delineator, ...)` is false. Keep the span-style fact.
- `tests/GanttCreator.Core.Tests/GanttStyleRegistryTests.cs` — the delineator-owns-preset fact: `UsedFallback` stays false; add the built-in foreign-key fact if the behaviour changes.
- `tests/GanttCreator.Core.Tests/StyleKeyWritePlannerTests.cs` — a blank delineator key heals to `DefaultDelineator`, not "no write".
- `tests/GanttCreator.Office.ContractTests/ExcelStyleKeyMutatorTests.cs` — rename the delineator fact to "refuses a delineator because it is a preset type".
- `tests/GanttCreator.Core.Tests/GanttStyleFamiliesTests.cs` — derive the expected set from `RequiresStyleKey` only.

Add:

- `Delineator_requires_no_style_key` — catalogue fact.
- `Delineator_ignores_a_row_style_key` — resolver fact.
- `A_delineator_selection_does_not_offer_the_custom_style_dropdown` — ribbon snapshot fact.

Every changed rejection or heal path ships a positive test in the same commit.

## Phase B — Cleanup items 1 and 3

Covered by A3 (resolver) and A7 (usability). No separate change.

## Phase C — Comment consolidation (item 4)

- Keep the ordering rationale on `src/GanttCreator.AddIn/EditableExportPreflight.cs`.
- Reference it from `src/GanttCreator.AddIn/CopyEditableCommand.cs` and `src/GanttCreator.AddIn/PastePreviewForm.cs`.
- Keep the `CriticalInterval` / `Delineator` exclusion in `PastePreviewForm` for child-only and plot-global reasons.

## Phase D — Deferred (item 2)

`SceneBuilder` silently falls back to the code-owned preset for `Delineator`, `Splitter`, and `Spacer` when the registry cannot resolve. Every other type refuses.

Deferred because:

- It is a behaviour change for three types.
- The strict-versus-lenient policy is not decided.
- `SceneBuilderTests.SharedStyles` does not include `DefaultDelineator`, so removing the fallback needs fixture work and a test sweep.

Record as a follow-up. Decision needed: strict (R2.7c, refuse) or lenient (fall back for every preset type).

## Phase E — Documentation

- `docs/adr/0049-delineator-named-style.md`: status **Superseded**. Add a new ADR carrying the one-sentence rule.
- `docs/work-items/R5.7-delineator-workflow.md`: rewrite the outcome.
- `docs/STATUS.md`: correct the R5.7 entry.
- `docs/work-items/R11.3-multi-chart-sheets.md` §13.4: rewrite to the uniform rule and the deleted flag.
- `docs/07-GANTT-ENTITY-GUIDE.md` §24: the delineator renders its preset; width and dash are edited in Theme settings; no custom style applies.
- `AGENTS.md`: add the invariant: "A type takes its style from exactly one place: the row for `Custom Activity` / `Custom Milestone`, otherwise its catalogue preset. The `Delineator` is a preset type."

## Verification

- Targeted tests: Core, Office contract, AddIn.
- `pwsh -NoProfile -File scripts/verify-quick.ps1`.
- `pwsh -NoProfile -File scripts/verify.ps1` on a clean tree.
- `pwsh -NoProfile -File scripts/verify-office.ps1`: human host. Steps: add a delineator, change its width and dash in Theme settings, confirm the chart updates; select it and confirm the Custom style dropdown is disabled; change a Custom Activity to Delineator and confirm the row heals.

## Risks

- Schema bump strands older workbooks until Repair. State the remedy in the handoff.
- Test churn in six files. Run the full suites, not a filter.
- `UsedFallback` assertions may flip for built-in types. It has no production reader; update with a reasoned note.
- Do not delete or weaken tests to reach green.
