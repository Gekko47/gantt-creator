# ADR-0088 — Workbook-session boundary for accepted render facts and deferred work

- **Status:** Draft (pending owner acceptance; drafted 2026-12-12 by architect decision for CR01+CR04+CR05b)
- **Date:** 2026-12-12
- **Plan:** [GanttCreator_Remediation_Work_Plan-ARCHITECTURE.md](../../plans/GanttCreator_Remediation_Work_Plan-ARCHITECTURE.md) §1.7
- **Related:** ADR-0078 D7 (session state keyed by chart), D10 (refresh captures chart at event time)

## Context

Accepted render facts, the shape-delta cache, deferred PNG preference writes, and pending
refresh/Type-heal work all cross asynchronous gaps (debounce timer, macro queue, chunked
export) during which the active workbook can change. The persisted `WorkbookId` is copied
with a workbook and cannot separate two open copies; Excel exposes no session key.

## Decision

1. The workbook-session boundary is an in-memory workbook-activation generation owned by
   the AddIn layer, incremented on workbook activation/state-change/close/teardown and
   never persisted.
2. Deferred work captures `(generation, GanttChartRef)`; publication requires generation
   unchanged and the captured chart still existing (by `GanttChartId`) in the active
   workbook, proven on the STA with no asynchronous gap before any write.
3. Proof failure drops or refuses the work with a typed trace; it never retargets to the
   active workbook/chart and never completes render or Type-normalisation for an inactive
   workbook.
4. `GanttChartRef` and Core are unchanged; `ShapeDeltaCache` keeps chart-id buckets reset
   on workbook change.

## Consequences

Switching away and back invalidates in-flight deferred work even when returning to the
origin workbook; the user re-runs Refresh. No schema migration. CR07b inherits this
disposition for origin-workbook closure during PNG export.

## Alternatives rejected

Retained per-workbook entries keyed by a session identity (no reliable key source; stale
resurrection; RCW lifetime); persisted `WorkbookId` as session key (collides in copies);
workbook `Name`/`FullName` as key (unsaved collisions, rename instability); workbook member
on `GanttChartRef` (conflates persisted with ephemeral identity, burdens Core).
