# Migrating a legacy Gantt workbook

> **Status**: document home fixed by R9.0 on 2026-12-09; the mapping
> content is authored and validated by
> [R9.6](work-items/R9.6-legacy-mapping-docs.md). Until that row lands,
> this page is intentionally a stub so the work-item link and the
> documentation gates resolve.

The row will add, in this file:

1. The manual mapping from representative legacy macro-tool columns to
   the 18 `tblGanttData` columns, with `Duration` documented as derived
   and read-only visible.
2. The step-by-step recreation procedure (copy the workbook, initialise
   the Gantt sheet, map values, leave engine columns alone, validate).
3. The explicit limitations list: no CPM, dependency logic, resource
   levelling, or percent-complete transfer; the product does not compute
   them.
4. One machine-readable `csv` mapping block parsed by
   `tests/GanttCreator.Core.Tests/LegacyMappingDocumentTests.cs` and a
   synthetic example validated against `GanttTableSchema.Default` and
   `EntityTypeCatalog`.

No automatic legacy import exists or is implied.
