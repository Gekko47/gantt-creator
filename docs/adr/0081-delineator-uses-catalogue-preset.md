# ADR-0081 — A Delineator uses its catalogue preset, not a row style key

- **Status**: Accepted
- **Date**: 2026-12-05
- **Supersedes**: [ADR-0049](0049-delineator-named-style.md)
- **Schema**: 34

## Context

ADR-0049 made the Delineator a style-key type so a user-authored style could set its line width. That model needed a second flag, `AcceptsRowStyleKey`, to stop the row key selecting a custom style, because a custom activity style has no stroke and rendered the delineator invisible. The exception leaked: the ribbon custom-style dropdown was gated on `RequiresStyleKey`, so it was offered on a Delineator row and every selection was refused.

The owner ruling is simpler: a Delineator has a preset, like every other non-custom entity. It is not linked to a custom style.

## Decision

1. `RequiresStyleKey` is the single flag. It is `true` only for `Custom Activity` and `Custom Milestone`, the types whose row chooses its style.
2. `Delineator` is `requiresStyleKey: false` with `DefaultStyleKey = "DefaultDelineator"`. `AcceptsRowStyleKey` is deleted.
3. `GanttStyleResolution` honours a row `StyleKey` only when the type requires one. Every other type resolves its catalogue preset, and `StyleKeyWritePlanner` rewrites the cell to that preset before render.
4. `IsStyleKeyUsable` answers only for types that require a key.
5. The `DefaultDelineator` preset stays on the Theme dialog's Entity styles tab. Its stroke, dash, width (`DelineatorLinePt`) and text are edited there, like every other built-in preset.
6. The ribbon custom-style dropdown is enabled only for a type that requires a key, so it is never offered on a Delineator.
7. A blank `StyleKey` on a required-style type resolves to that type's default preset (`CustomActivity` / `CustomMilestone`); it is not a validation error. The cell stays blank and the scene resolves the default, so the ribbon's `None` item keeps its meaning. Label and colour validation run against the default preset. The `StyleKeyRequired` code is removed.

## Consequences

- Schema version 34 changes the Delineator's `tblGanttTypes` `RequiresStyleKey` from `TRUE` to `FALSE`. The catalogue hash moves. There is no migration (ADR-0029 D6); Repair rewrites the catalogue.
- A cleared style no longer blocks the row: the Custom Activity and its child Delineator remain renderable, and the cell keeps the `None` meaning until a style is chosen.
- The reference scene golden and the representative raster baselines were regenerated because the fixture's explicit `BottomLeft` delineator label is now honoured by the validator, which previously dropped it without a style registry.
- ADR-0049 is superseded. Its style-key model and its D4 ribbon predicate are withdrawn.

## Alternatives rejected

- **Keep `AcceptsRowStyleKey` and patch the ribbon.** Rejected: the exception is the defect.
- **Keep the Delineator style-keyed and render only `DefaultDelineator`.** Rejected: it leaves a custom-style control and a row key that mean nothing.
