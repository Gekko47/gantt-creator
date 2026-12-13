# Environment and first run


<!-- SKILL-SUMMARY:START -->
Dev-machine baseline, first-run install checklist, and the offline
acceptance check for this repo.

Do not get wrong:
- Record actual installed versions in the work item and CI output;
  never silently develop against a different baseline than the one
  recorded in the baseline table of `docs/01-ENVIRONMENT.md`.
- Trust the Windows build number, not the `ProductName` registry
  string, which can misreport "Windows 10 Pro" on a Windows 11 host.
- The IDE in use is Visual Studio 2026 Community (see ADR 0003), not
  a generic "VS 2022 17.14+" — check the ADR before assuming version
  parity with the baseline table in `docs/01-ENVIRONMENT.md`.
<!-- SKILL-SUMMARY:END -->

<!-- SKILL-TOOLS:START -->
- `combined-mcp-server__run_commands` — run `dotnet --info`, `(Get-CimInstance Win32_OperatingSystem).BuildNumber`, and other environment probes.
- `combined-mcp-server__read_file` — read `global.json`, `Directory.Packages.props`, `tool-versions.psd1` to verify pinned versions.
- `dotnet_build` / `dotnet_test` — run the offline acceptance check; build and test without Office.
- `dotnet_packages` — audit NuGet references for outdated/vulnerable versions against the baseline.
- `combined-mcp-server__read_file` on `docs/adr/` — check ADRs before assuming version parity (e.g. ADR 0003 for VS version).
<!-- SKILL-TOOLS:END -->

## Supported development baseline

Record actual versions in the first work item and CI output. Do not silently develop against a different baseline.

| Component | Baseline | Why |
| --- | --- | --- |
| OS | Windows 11 x64 | Office COM, clipboard, RibbonX, and Excel-DNA are Windows-hosted. The actual host is Windows 11 25H2 (build 26200); see `docs/adr/0005-windows-host-build-number.md`. The `HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion` `ProductName` string may report "Windows 10 Pro" on some configurations; trust the build number, not the string. |
| Excel/PowerPoint | Microsoft 365 desktop, x64 | Primary deployment target and `ppPasteShape` host |
| Visual Studio | 2026 Community (18) | Excel launch/debug and Copilot Agent Mode; the verification IDE per `docs/adr/0003-visual-studio-2026.md`. VS 2022 17.14+ remains a relaxed portability target for release rehearsal, not a hard requirement |
| .NET | SDK 10 LTS and Desktop Runtime 10 x64 | Current Excel-DNA 1.9 guidance |
| Excel-DNA | 1.9.0 | Produces the `.xll` and hosts RibbonX/C# |
| VS Code | Current stable | Cline workspace and cross-platform editing |
| PowerShell | 7.x for repository/dev scripts; Windows PowerShell 5.1+ for `scripts/install-addin.ps1` | Repository scripts run on PowerShell 7.x. The user-facing installer `scripts/install-addin.ps1` runs on Windows PowerShell 5.1+ (the `powershell.exe` on a clean Windows 11 PC); PowerShell 7 also works. All other scripts keep their PS7 gate. |
| Git | Current Git for Windows | Source control and hooks |

Pin application dependencies in `Directory.Packages.props`. Pin the SDK with `global.json` after confirming the exact installed `.NET 10` feature band. Use `rollForward: latestFeature`, not a floating major version.

**Clean-machine runtime prerequisite (measured 2026-12-13).** A clean Windows 11 PC with no .NET runtime installed shows an Excel-DNA loader prompt naming ".NET Desktop Runtime 6.0.2 (x64)". That text is the Excel-DNA 1.9 native loader's hardcoded missing-`hostfxr` message (`Source/ExcelDna.Host/host.cpp` at tag `v1.9.0`: `CoreHostLibMissingFailure` → ".NET Desktop Runtime 6.0.2+ … is not installed"); it does **not** mean 6.0.2 is required or sufficient — it means no `hostfxr` was found by the loader search (`DOTNET_ROOT` env var first, then registry `SOFTWARE\dotnet\Setup\InstalledVersions\`, then Program Files), which includes x86-only and per-user installs. The packed XLL now embeds our own runtimeconfig (`ExcelAddInCustomRuntimeConfiguration`, `RuntimeFrameworkVersion=10.0.0`, `RollForward=LatestMinor` in `GanttCreator.AddIn.csproj`), requesting `Microsoft.NETCore.App` 10.0.0 and `Microsoft.WindowsDesktop.App` 10.0.0. The prerequisite is therefore the **.NET 10 Desktop Runtime x64**, installed with the exact installer `windowsdesktop-runtime-10.0.x-win-x64.exe`; the x86 installer and per-user installs (the `dotnet-install` script / profile folder) do **not** satisfy the loader. `DOTNET_ROOT` must be empty or `C:\Program Files\dotnet` — a `DOTNET_ROOT` pointing elsewhere hides the machine runtime from the loader. `scripts/install-addin.ps1` checks for a 10.x `Microsoft.WindowsDesktop.App` shared framework **and** `host\fxr\10.x\hostfxr.dll` under `-DotNetRoot`, refuses Install/Update when `DOTNET_ROOT` mismatches the effective root, and `-CheckRuntime` prints the diagnostic state (exit 0, no changes). Installing .NET 6 alone does not satisfy the add-in.

## Installation checklist

### Visual Studio

In Visual Studio Installer:

1. Install or modify Visual Studio 2026.
2. Select **.NET desktop development**.
3. In individual components, confirm the `.NET 10 SDK`, Git for Windows, and NuGet package manager.
4. Install GitHub Copilot if using Visual Studio's built-in agent.
5. Start Visual Studio, sign in, then check **Help > About**.

The `Office/SharePoint development` workload is not required by Excel-DNA itself. Install it only if a later approved task needs Visual Studio's Office tooling. The deployed add-in is Excel-DNA, not VSTO.

### Office

1. Install desktop Excel and PowerPoint with the same architecture.
2. Open each application once and dismiss first-run prompts.
3. In Excel **File > Account > About Excel**, record version, build, update channel, and 32/64-bit status.
4. Keep Office updates enabled on developer machines. Release testing also needs one controlled build representing production.

### VS Code and Cline

1. Install VS Code, C# Dev Kit, and Cline from their official publishers.
2. Open the repository root.
3. In Cline's rules view, enable `AGENTS.md`.
4. Confirm project skills appear from `.cline/skills/`.
5. Do not enable blanket auto-approval. Safe read-only commands and targeted test commands may be approved per workspace after review.

### Copilot Agent Mode

1. Use Visual Studio 2026 (18) or later.
2. Open **Tools > Options > GitHub > Copilot**.
3. Enable Agent Mode, planning, and repository custom instructions.
4. Check that `.github/copilot-instructions.md` appears in response references.
5. Use prompt files under `.github/prompts/` for repeatable tasks.

## Visual Studio orientation for a first-time user

Open `GanttCreator.sln`, then use these windows:

| Window | Open from | Use in this project |
| --- | --- | --- |
| Solution Explorer | **View > Solution Explorer** | Navigate projects, references, resources, and tests |
| Error List | **View > Error List** | Compiler/analyzer errors; keep filters on entire solution |
| Output | **View > Output** | Select Build or Debug to see the first real failure |
| Test Explorer | **Test > Test Explorer** | Run/filter unit and Office integration tests |
| Git Changes | **View > Git Changes** | Review changed/untracked files; do not commit blindly |
| Object Browser | **View > Object Browser** | Confirm real COM types, members, parameters, and enums |
| Modules | while debugging: **Debug > Windows > Modules** | Confirm which XLL/DLL and symbols Excel loaded |

Set the toolbar configuration to `Debug` and platform to `x64`. If x64 is missing, open **Build > Configuration Manager**, create x64 from Any CPU, and make every Office-hosted project use x64. Core tests may remain Any CPU, but a uniform x64 solution configuration is easier for a beginner.

Useful actions:

- `Ctrl+Shift+B`: build the solution without starting Excel.
- `F5`: start Excel under the debugger.
- `Ctrl+F5`: start without debugging; use only for a smoke check.
- `F9`: toggle a breakpoint on a callback/application-service line.
- `F5` while paused: continue.
- `Shift+F5`: stop debugging. Prefer closing Excel normally first.
- Right-click one test or project in Test Explorer to run a narrow test while coding.

Build reads source and produces binaries; it should be routine. Rebuild first cleans outputs and is slower. Do not use Clean/Rebuild as a ritual—use it when evidence points to stale output or locked artifacts.

Use the CLI for package changes so the diff is obvious and repeatable. Review `Directory.Packages.props` and lock-file changes before accepting them. Use Visual Studio's NuGet UI for inspection, not as permission for an agent to upgrade unrelated packages.

### Daily development loop

1. Pull/rebase according to the team's Git policy and create the roadmap branch.
2. Open the solution in Visual Studio and the same repository root in VS Code if using Cline.
3. Run `pwsh ./scripts/verify-quick.ps1` before editing; an initial failure is not caused by the new task.
4. Implement and run narrow tests without Excel where possible.
5. Close any Excel debugging instance before rebuilding the XLL.
6. Use F5 only for the smallest live behaviour that cannot be proved without Office.
7. Run full verification, inspect the entire diff, and obtain human review before committing.

Keep only one debugging Excel instance unless the test explicitly needs more. Give test workbooks an obvious synthetic title so they cannot be mistaken for live work.

## Repository bootstrap

Create projects with the CLI or equivalent Visual Studio dialogs:

```powershell
dotnet new sln -n GanttCreator
dotnet new classlib -n GanttCreator.Core -o src/GanttCreator.Core -f net10.0
dotnet new classlib -n GanttCreator.Raster -o src/GanttCreator.Raster -f net10.0
dotnet new classlib -n GanttCreator.Office -o src/GanttCreator.Office -f net10.0
dotnet new classlib -n GanttCreator.AddIn -o src/GanttCreator.AddIn -f net10.0
dotnet new xunit -n GanttCreator.Core.Tests -o tests/GanttCreator.Core.Tests -f net10.0
dotnet new xunit -n GanttCreator.Raster.Tests -o tests/GanttCreator.Raster.Tests -f net10.0
dotnet new xunit -n GanttCreator.Office.ContractTests -o tests/GanttCreator.Office.ContractTests -f net10.0
dotnet new xunit -n GanttCreator.Office.IntegrationTests -o tests/GanttCreator.Office.IntegrationTests -f net10.0
dotnet new xunit -n GanttCreator.AddIn.Tests -o tests/GanttCreator.AddIn.Tests -f net10.0
```

The templates accept the base TFM reliably. After creation, change Raster, Office, AddIn, and their test projects to `net10.0-windows`; leave Core and Core.Tests on `net10.0`. Add all projects to the solution and only the references allowed by `docs/02-ARCHITECTURE.md`. The plain Core target prevents an accidental Windows dependency from compiling there.

Then:

1. Copy root `.editorconfig` and `Directory.Build.props` into place.
2. Add central package management and package lock files.
3. Add `ExcelDna.AddIn` 1.9.0 only to AddIn.
4. Build before writing application code.
5. Commit bootstrap and dependencies separately.

## Excel-DNA first run

Excel-DNA's official current flow is a C# class library targeting `net10.0-windows` with the `ExcelDna.AddIn` 1.9.0 package. A successful build generates architecture-specific XLL output.

Start with an `IExcelAddIn` implementation and one safe diagnostic command. Add RibbonX only after the XLL loads. This separates host-loading failures from Ribbon XML/callback failures.

Debug sequence:

1. Close all Excel processes you own. Check Task Manager before assuming a build issue.
2. Build the AddIn project in `Debug|x64`.
3. Press F5. If the Excel-DNA package did not configure startup, set the project debug external program to the installed `EXCEL.EXE` and pass the generated `.xll` as the command argument.
4. Accept the session-only security notice.
5. Hit a breakpoint in `AutoOpen` or the diagnostic callback.
6. Confirm Excel's bitness matches the loaded XLL.
7. Close Excel from the UI after the test so the debugger detaches cleanly.

Never solve an XLL load failure by copying random DLLs into the Office directory or disabling Trust Center protections globally.

If Excel reports that the add-in source has been blocked because it is untrusted and offers no option to trust it, the XLL carries a Mark of the Web (`Zone.Identifier`, ZoneId=3) from being downloaded or copied from another machine or share. For add-in files Excel deliberately shows no trust button in that state (Microsoft Learn, *Macros from the internet are blocked by default in Office*); a trusted-publisher entry does not bypass it. The two documented escapes are: (1) remove the mark from that one file — right-click the XLL, Properties, General tab, tick **Unblock**, Apply (or `Unblock-File -LiteralPath <path>` in PowerShell) — then reopen it and accept Excel-DNA's session prompt; or (2) add the folder holding the XLL to **File > Options > Trust Center > Trust Center Settings > Trusted Locations** (tick *Subfolders of this location are also trusted*) and reopen. `scripts/install-addin.ps1` already unblocks the copy it installs; opening a loose XLL directly from Downloads still needs one of these two steps. Measured on a clean Windows 11 PC 2026-12-13: the packed XLL is unsigned (`NotSigned`), so neither escape is a substitute for the deferred public signing gate (L22).

## Local data and fixtures

- Store synthetic workbooks under `tests/fixtures/`; never use customer data.
- Put the legacy `.xlsm` and screenshots in a locally ignored `reference/` directory if licensing permits. They are not release inputs.
- Keep golden PNGs small and focused. Store the input scene beside each approved output.
- Keep exports, logs, `TestResults`, and Office recovery files ignored.

## Common failures

| Symptom | Evidence to collect | First checks |
| --- | --- | --- |
| Excel opens but add-in does not load | Excel-DNA log, Output window, bitness | XLL architecture, runtime installed, Trust Center prompt |
| Loader prompt naming ".NET Desktop Runtime 6.0.2 (x64)" | `install-addin.ps1 -CheckRuntime` output; `DOTNET_ROOT` value | No `hostfxr` found by the loader search: install `windowsdesktop-runtime-10.0.x-win-x64.exe` (not the x86 or per-user install) and ensure `DOTNET_ROOT` is empty or `C:\Program Files\dotnet`, then restart Excel |
| "Add-in source has been blocked because it is untrusted", no trust option offered | `Zone.Identifier` stream on the XLL; Authenticode status | Mark of the Web: Unblock the file or add its folder to Trusted Locations (see *Excel-DNA first run*); do not disable Trust Center globally |
| Build says XLL/DLL is in use | locking process and PID | close Excel; check orphaned `EXCEL.EXE` from integration tests |
| Ribbon tab missing | Ribbon XML validation and callback logs | resource name, namespace, unique IDs, callback signature |
| Breakpoint not hit | loaded module path and symbols | Debug build, correct XLL, correct Excel process |
| `COMException` on a valid member | HRESULT, Office build, STA/thread | main thread, released proxy, workbook/slide still open |
| PowerPoint paste fails | clipboard formats and requested data type | source group copied, PowerPoint visible/ready, `ppPasteShape` supported |
| PNG text differs by machine | font name/version and scale | pinned installed font, invariant culture, renderer/native asset version |
| Test hangs | process list and last observable step | no modal Office dialog, no arbitrary sleep, cleanup deadline |
| Test passes locally but fails on clean CI | missing artifact under `bin/` or `publish/` | does the verify-script step produce the artifact the test reads? |
| Culture-dependent test failure | passes on `en-US`, fails on `de-DE` | is the production code using `InvariantCulture` and was the test run under a comma-decimal culture? |
| CA1707 fires on production code | analyzer diagnostic | is the suppression in `tests/Directory.Build.props` only, not the root? |

Apply the bounded retry rule in `AGENTS.md`. Preserve the first useful exception and HRESULT; later wrapper messages often discard the cause.

## Security and offline check

Before the first release candidate:

1. Disconnect the network.
2. Start Excel, load the add-in, create and refresh a chart.
3. Copy editable, send to an already installed PowerPoint, and export PNG.
4. Confirm no delayed package restore, web font, telemetry, online help, update check, or licence request occurs.
5. Inspect logs for workbook content and secrets. Logging must contain identifiers and counts, not activity descriptions or dates by default.

The development machine may need the internet for initial tool/package installation. The built product must not.
