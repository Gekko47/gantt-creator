# Evidence — `Application.OnUndo` and the Ctrl+Z route (plan §8 spike)

## Command

```text
pwsh -NoProfile -File scripts/probe-ctrl-z-undo.ps1 -OutputPath scripts/_artifacts/probe-ctrl-z-undo.json
```

The probe registers the packed XLL into a scratch Excel instance, registers an `OnUndo`, tries
`Application.Run` in both addressable forms, then calls `Application.Undo()` and looks for the
add-in's own `gantt.undo.ctrlz invoked=true` record. It closes without saving.

## Results (2026-12-05, Excel 16.0 x64, Excel-DNA 1.9.0, packed `AddIn64-packed.xll`)

| Attempt | `RegisterXLL` | add-in load line | `OnUndo` accepted | `Run` bare | `Run` XLL-qualified | `Undo()` invoked | record |
| --- | --- | --- | --- | --- | --- | --- | --- |
| 1 — macro method named `UndoPaste` | true | yes | true | false | not tried | false | absent |
| 2 — same, qualified name added to the probe | true | yes | true | false | false | false | absent |
| 3 — macro renamed `GanttCreatorUndoPaste`, fresh build | true | yes | true | false | false | false | absent |

Error text in every failing call, both forms:

```text
Cannot run the macro 'GanttCreatorUndoPaste'. The macro may not be available in this workbook or all
macros may be disabled.
```

Attempt 3 matters because attempt 1 and 2 named a macro that did not exist: `[ExcelCommand]` with no
explicit name registers the **method's** name, and the method was `UndoPaste` while the probe asked
for `GanttCreatorUndoPaste`. The method was renamed so the product-prefixed name the probe and plan
name is the real registered name (pinned by `The_ctrl_z_macro_name_matches_its_attributed_method`),
and the failure survived the rename.

Attempt 2's first run was invalid for a second reason and is reported here rather than hidden: a
headless Excel process left by an earlier probe still held `AddIn64-packed.xll`, so the pack step
failed and the run measured the previous binary. The process was stopped (only window-less
automation instances were touched), the build re-ran clean, and attempt 3 measured the new binary.

## Findings

- `RegisterXLL` loads the packed add-in and its own load path runs — the add-in writes
  `open addin-version=… xll=GanttCreator.AddIn-AddIn64-packed.xll` for every probe run. So the
  macro was not missing because the add-in failed to start.
- `Application.OnUndo` does not validate its procedure name. It accepted a name that
  `Application.Run` then refused, so "OnUndo accepted it" is never evidence of the route working.
- The `[ExcelCommand]` procedure is not reachable through `Application.Run` in either the bare or
  the XLL-qualified form on this host, with `ExplicitExports="false"` in the generated DNA and the
  add-in loaded.
- Two evidence-led attempts were spent on the name form (bare, then qualified) plus the rename;
  no further variant was tried, per the bounded-retry rule.

## Verdict

**FAIL.** Production registers no `Application.OnUndo`. The Ctrl+Z route is not enabled; the
ribbon **Undo paste** button stays the only route, which is the degraded outcome plan §8 already
specifies for a failed spike. `CtrlZUndoPasteMacro` remains the spike's instrument so the probe can
be re-run on each supported Excel build; nothing in the add-in names it.
