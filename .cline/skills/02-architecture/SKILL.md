---
name: 02-ARCHITECTURE
description: Product boundary; one-visible-sheet + _GanttCreatorConfig contracts; scene-first rendering and renderer equivalence; COM ownership; binding C# and architecture conventions (nullable/analyzers, immutability, DateOnly, geometry rounding, DI boundaries, save/restore, XML doc). Trigger on architecture, worksheet-schema, COM, or C#-convention questions.
---

Product boundary, worksheet contracts, scene-first rendering model,
and COM/error-handling rules for the add-in.

Do not get wrong:
- One or more visible Gantt chart sheets plus exactly one `xlSheetVeryHidden`
  `_GanttCreatorConfig` worksheet (R11.3, ADR-0078). A sheet is a chart when it
  carries a contract-named data table (`tblGanttData`, `tblGanttData_2`, …) and a
  sheet-scoped `GanttCreator.ChartId`; the Duplicate command is the only path that
  creates a second chart. Initialisation still produces one visible worksheet for
  the adopted-blank target, or two for the create path (the preserved original plus
  the new `Gantt Data` sheet) — never a second helper sheet, never schedule rows,
  shapes, or logs on the VeryHidden sheet, and never hiding an existing worksheet
  during initialization.
- `verify-quick.ps1`/`verify.ps1` are the only authoritative producers
  of `bin/`, `publish/`, and `coverage/` — a test that reads one of
  these artifacts without naming the producing step is a drift risk
  (see docs/04-TEST-STRATEGY.md "Build pipeline traceability").
- This is not a CPM scheduling engine; it must never imply it
  calculates contractual entitlement or delay causation.
- The "C# and architecture conventions" section at the end of this doc
  is binding for every C# change: nullable/analyzers on, immutable Core
  types with `DateOnly`, point-based geometry with one rounding policy,
  injected clock/dialog/clipboard/Office/logging boundaries, no
  `dynamic`, Excel state save/restore in `try/finally`.

---

## Tools

- `vscode-mcp__get_diagnostics` — surface nullable/analyzer violations; the binding C# conventions are compiler-grade checks.
- `roslyn_analyze` — enforce architecture invariants (dependency direction, no `dynamic`, no chained COM calls) during review.
- `dotnet_packages` — verify Core has no Office/Excel-DNA/SkiaSharp/UI dependency.
- `ast_grep_search` — find pattern violations (`Thread.Sleep`, `Task.Run` around COM, chained COM property access).
- `vscode-mcp__get_symbol_lsp_info` / `get_references` — trace DI boundaries and verify injected vs. direct instantiation.
- `dotnet_test` on `GanttCreator.Architecture.Tests` — run the architecture test layer after any structural change.

---

## Where to read more

- Full reference: `docs/02-ARCHITECTURE.md` (this is the canonical source; there is no separate copy under .cline/skills/)
