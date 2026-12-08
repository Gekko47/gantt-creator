# Ribbon layout reshape — plan

Status: **plan only. No production code, Ribbon XML, test, script or `docs/STATUS.md` change is made by this document.**
Scope: reshape the existing `Gantt Creator` tab so it is narrower, ordered by workflow, and uses large split buttons where the primary action is unambiguous. No command is removed or renamed.
Work item: [`docs/work-items/R5.27-ribbon-layout-reshape.md`](../docs/work-items/R5.27-ribbon-layout-reshape.md). Design record: this plan and its review.

---

## Revision 2 — response to review

Review: [`plans/RIBBON-LAYOUT-RESHAPE-PLAN-REVIEW.md`](RIBBON-LAYOUT-RESHAPE-PLAN-REVIEW.md) (code-review mode, 2026-12-08), verdict **Request changes, 5 blocking**. This revision resolves all five. The review's own finding numbers differ from the brief's; both are shown.

| Brief id (review id) | Finding | Resolution | Where it now lives |
|---|---|---|---|
| **B1** (review B3) | Nested `<box>` is unproven; a schema violation loses the whole tab | **Retained and proven.** Microsoft Learn's `Box` class page (CT_Box, Office2010.CustomUI) lists `box` as a legal child of `box` and names CT_Box as its own referrer. The citation is added, and a one-edit flattening fallback with its own width arithmetic is defined. | §2.1 F26, §3.8, §5.3.2, §7.4, §8 steps 5–6 |
| **B2** (review B1) | Step 0 asserts 50 `onAction` names; the XML has 46 | **Corrected.** 46 distinct `onAction` names over 69 attributes, and 4 distinct `onChange` names over 4 attributes, each owned by an `editBox`. The XML side of the retention test is derived at test time and compared as sets; the committed baselines are sets, not a single total, and the counts are only a secondary guard against duplicate ids. | §2.1 F5, §9.3 tests 1–2, §8 step 1 |
| **B3** (review B2) | Open log is a recovery command behind a gate it recovers from | **`spbDiagnostics` is withdrawn.** Open log stays a top-level control with its unchanged `LogAvailable` gate; Diagnostics keeps its two ordinary buttons. The union-gate alternative is recorded and rejected: it still needs a menu to open beside a disabled primary in the log-without-workbook state. A per-state accessibility table proves no state loses a command. | §2.3 U3, §5.3 Diagnostics, §6.2–§6.4, §10.2 R3 |
| **B4** (review B4) | §9.1 orders a reorder of a test that groups by element type | **Retracted.** The pin changes by zero entries. §9.1 now quotes what each affected test asserts, states what moves and what does not, and why no assertion is weakened. | §4.6 row 1, §9.1 |
| **B5** (review B5) | No work item exists | **Raised.** [`R5.27-ribbon-layout-reshape.md`](../docs/work-items/R5.27-ribbon-layout-reshape.md) is created in the repository's work-item format and carries D1–D5 as gate decisions. The plan references it from the header, step 0 and §12. | Header, §8 step 0, §12 |

**Design delta from revision 1, in full.**

- `spbDiagnostics` and `mnuDiagnostics` are no longer created. Open log is not demoted; it keeps its own top-level button. The Diagnostics group is structurally unchanged (+72 px versus revision 1, and the group is now 156 px, the same as before).
- The two nested-box structures are kept, now against a Microsoft citation, with the flattening fallback documented in §5.3.2.
- The Columns split is placed **before** `btnRemove` inside Data (review N5), so the recovery control is not the neighbour of the destructive one.
- Every callback count, width row and test-impact statement that revision 1 got wrong is corrected in place; no corrected number survives in a second, contradictory form.
- The remaining demotions are two, not three: Undo paste and Send to PowerPoint. Each is justified in §5.4.1 and D3/D4.
- Nothing is disputed with evidence: every blocking finding is accepted and resolved.

---

## 1. Outcome statement

The single `Gantt Creator` tab is re-grouped from eleven groups to eight — Get started, Data, Outline, Format, Chart, Sheet, Export, Diagnostics — by folding the one-control Columns group into Data, merging Labels and Style into one Format group, and merging Size into Chart as a second three-row column. Two secondary commands (Undo paste, Send to PowerPoint) move into the menu of the split button whose primary action they extend, and one new split container (Copy editable) gives that primary a large button shape. Open log stays a top-level control, because it is a recovery command behind a different gate from Diagnostics (ADR-0058). Every existing command id, `onAction`/`onChange` callback, `getEnabled`/`getVisible` rule and keytip is preserved: the command-bearing id set is identical before and after (73 ids, empty difference). Projected ribbon width falls by 29.1% on the stated width model, and the number of top-level clickable commands falls from 42 to 40.

---

## 2. Evidence ledger

### 2.1 Facts (verified in this repository unless a URL is given)

| # | Fact | Source |
|---|---|---|
| F1 | The RibbonX document is `src/GanttCreator.AddIn/RibbonResources/Ribbon.xml`, embedded through `RibbonResources.resx` and read by `GanttRibbon.GetCustomUI` | [`Ribbon.xml`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:1); [`GanttRibbon.cs`](../src/GanttCreator.AddIn/GanttRibbon.cs:70) |
| F2 | The tab declares **11 groups** in document order: `grpGetStarted`, `grpData`, `grpOutline`, `grpColumns`, `grpLabels`, `grpStyleTheme`, `grpPlotArea`, `grpPlotSize`, `grpSheet`, `grpExport`, `grpDiagnostics` | `Ribbon.xml` lines 14, 20, 91, 116, 129, 146, 162, 202, 247, 293, 308 |
| F3 | The XML carries **135 structural id-bearing elements** (1 tab, 11 groups, 13 boxes, 12 labelControls, 9 splitButtons, 9 menus, 7 menuSeparators, 54 buttons, 7 toggleButtons, 6 dropDowns, 4 editBoxes, 2 checkBoxes) **plus 13 `item` ids** — 148 id-bearing attributes in total | derived from `Ribbon.xml` |
| F4 | **73 command-bearing controls**: 54 `button`, 7 `toggleButton`, 6 `dropDown`, 4 `editBox`, 2 `checkBox` | derived from `Ribbon.xml` |
| F5 | **46 distinct `onAction` names over 69 `onAction` attributes**, plus **4 distinct `onChange` names over 4 `onChange` attributes**, every one of them on an `editBox`: `OnPlotStartDateChange`, `OnPlotFinishDateChange`, `OnMarginCmChange`, `OnSizeWidthCmChange`. The two sets are bound by different attribute names and are pinned separately | `Ribbon.xml` lines 169, 177, 228, 238 (`onChange`); all other action attributes; implementations in [`GanttRibbon.cs`](../src/GanttCreator.AddIn/GanttRibbon.cs:87) and [`GanttRibbon.Callbacks.cs`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:30) |
| F6 | **Control enablement** is `RibbonState.IsEnabled` (fail-open on unknown ids); **group visibility** is `RibbonState.IsVisible` (fail-closed). Groups do not use `IsEnabled` | [`RibbonState.cs`](../src/GanttCreator.AddIn/RibbonState.cs:259), [`RibbonState.cs`](../src/GanttCreator.AddIn/RibbonState.cs:427) |
| F7 | Every group carries `getVisible="GetVisible"`, and a ribbon test fails if any group omits it | `Ribbon.xml`; [`GanttRibbonXmlTests.cs`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:59) |
| F8 | `RibbonControlIds` names every gated control and every group id. **No test enumerates the XML against it**, so a missed constant is silently unpinned; §9.3's retention and gate-map assertions are what close that gap | [`RibbonControlIds.cs`](../src/GanttCreator.AddIn/RibbonControlIds.cs:14); no enumerating test exists |
| F9 | A pin covers every `getEnabled`-bearing button/toggle/dropDown/menu/editBox, **grouped by element type**: all `button` in document order, then `toggleButton`, then `dropDown`, then `menu`, then `editBox`. It is not one global document order and it does not select `splitButton` at all | [`GanttRibbonXmlTests.cs`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:375), query at `:408-417`, self-documentation at `:510-512` |
| F10 | A test pins the exact children of the Style group and asserts the Chart-title button lives in Labels, not Style | [`GanttRibbonXmlTests.cs`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:96) |
| F11 | A test pins the Sheet group as `[Refresh split, 4-row stack, Fix split]` with the stack order Warnings, Cell lock, Chart lock, Duplicate chart | [`GanttRibbonXmlTests.cs`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:150) |
| F12 | A test pins the Data group's direct `splitButton` children as exactly the four add/paste splits | [`AddRowRibbonTests.cs`](../tests/GanttCreator.AddIn.Tests/AddRowRibbonTests.cs:20) |
| F13 | Tests pin the Chart group's label rows, the time scale as the **only** `dropDown` in that group, and the Size group by its literal id `grpPlotSize` | [`GanttRibbonChartTests.cs`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:26), [`:76`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:76), [`:118`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:118) |
| F14 | A test pins that Outline sits between Data and Labels | [`CollapseGroupsRibbonTests.cs`](../tests/GanttCreator.AddIn.Tests/CollapseGroupsRibbonTests.cs:53) |
| F15 | Every actionable control must carry a unique keytip plus a screentip and supertip, and keytips are unique case-insensitively | [`GanttRibbonXmlTests.Callbacks.cs`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.Callbacks.cs:353) |
| F16 | Every callback attribute is arity-checked per element type (`button` vs `toggleButton` vs `dropDown` vs `editBox`) | [`RibbonCallbackSignatureTests.cs`](../tests/GanttCreator.AddIn.Tests/RibbonCallbackSignatureTests.cs:45) |
| F17 | Ribbon ids are unique across the whole tab; a duplicate id fails the live load | [`GanttRibbonXmlTests.cs`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:559) |
| F18 | `scripts/verify-quick.ps1` runs `check-ribbon-glyphs.ps1` and `check-ribbon-icons.ps1`; the glyph checker fails if the XML and `RibbonGlyphCatalog.g.cs` disagree about which control serves `GetGlyph`. The XML↔catalogue agreement loop is at `:241-289`; `:236` is the separate `imageMso` check | [`verify-quick.ps1`](../scripts/verify-quick.ps1:106); [`check-ribbon-glyphs.ps1`](../scripts/check-ribbon-glyphs.ps1:241) |
| F19 | The 2026-12-02 layout moved Repair into Sheet and placed the Fix split last; the Sheet group's stack order is an owner ruling (R5.18e) | `Ribbon.xml` lines 243–285; `GanttRibbonXmlTests.cs:150` |
| F20 | `getVisible` visibility is `Mode != FirstRun` for Data/Outline/Columns/Labels/Style/Chart/Size/Sheet, `Mode == Ready` for Export, `Mode == FirstRun` for Get started, and always-on for Diagnostics | `RibbonState.cs` lines 427–444 |
| F21 | The tab is a single tab (`tabGanttCreator`), and `IRibbonUI.ActivateTab` targets exactly that id | `Ribbon.xml` line 5; [`RibbonControlIds.cs`](../src/GanttCreator.AddIn/RibbonControlIds.cs:389); ADR-0058 |
| F22 | `dropDown` and `editBox` **cannot be children of a menu** in the Office 2010 custom UI schema | CT_MenuRegular child list, Microsoft Learn (`MenuRegular` class page) |
| F23 | `splitButton` children are exactly one `button` **or** `toggleButton`, then one `menu` | CT_SplitButton, Microsoft Learn (`SplitButton` class page) |
| F24 | `size` is `large` or `normal`, and is declared on `button`, `toggleButton`, `splitButton`, `gallery`, `menu`, `dynamicMenu`; it is **not** declared on `editBox` or `comboBox` | `SizeValues`, `Button.Size`, `ToggleButton.Size`, `SplitButton.Size`, `Gallery.Size`, `Menu`, `EditBox`, `ComboBox` pages, Microsoft Learn |
| F25 | `menuSeparator` is a legal child of a menu, including the menu inside a splitButton | CT_MenuSeparator and CT_SplitButtonRegular child lists, Microsoft Learn; shipped at [`Ribbon.xml:34`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:34) |
| F26 | **`box` is a legal child of `box`.** CT_Box's child list includes `box: A CT_Box element`, and the page names CT_Box itself among the types that reference it; the schema fragment is `<xsd:group ref="EG_Controls" minOccurs="0" maxOccurs="1000"/>` | Microsoft Learn, "Box Class" (DocumentFormat.OpenXml.Office2010.CustomUI), §2.3.23 CT_Box: <https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.box?view=openxml-3.0.1>, retrieved 2026-12-08 |

### 2.2 Inferences (stated as such, not as facts)

| # | Inference | Why it matters |
|---|---|---|
| I1 | The screenshots in the request show an **older build** than the repository XML: they start with Sheet and show no Export/Diagnostics groups, while the XML places Sheet ninth and adds Export and Diagnostics. The XML inventory below is treated as authoritative. | Prevents planning against a stale surface |
| I2 | Microsoft publishes no numeric pixel width for Office RibbonX groups, so the width table in §7 is a **model with stated assumptions**, not a measurement. | The fit claim is conditional; §10 makes the live measurement a gate |
| I3 | Excel lays sibling `box` children out as columns, but the repository's own comments describe three-storey grids, so host rendering of sibling boxes is not settled offline. The width model uses a horizontal-sum rule and states the sensitivity. | Absolute widths may be ~2× off; the relative reduction is the robust number |
| I4 | Undo paste inside the Paste menu keeps its own `getEnabled` because menu items are queried when the menu opens; the test that pins it searches all `button` descendants, so it still finds it. | Supports the demotion as behaviour-preserving |
| I5 | A splitButton with no `getEnabled` leaves its arrow live; for Diagnostics this is correct because the log item is meaningful independently of a workbook. For Copy/Send both children share one gate, so the container takes that gate. | Avoids the 2026-12-02 "live arrow beside a dead primary" defect |

### 2.3 Unknowns

| # | Unknown | Handling |
|---|---|---|
| U1 | Whether `dropDown` and `checkBox` accept a `size` attribute (not confirmed on the schema pages read) | The design never places `size` on either |
| U2 | The exact `dynamicMenu` content callback name (`getContent` was not verified) | Not used by this design |
| U3 | Whether a disabled splitButton primary still opens its menu in Excel | **No longer a design dependency.** Revision 2 places no recovery command behind a disabled primary: `spbCopySend`'s children share one gate, and Open log keeps its own top-level button. Recorded as a host observation only |
| U4 | Absolute width in pixels of each control on the reference host | Office gate measurement (§9) |
| U5 | Whether Excel re-queries a menu item's `getEnabled` on every menu open rather than caching it | Live check with Undo paste in the Paste menu |
| U6 | Whether merging Chart and Size changes the host's group-collapse order in a way users notice | Live check at 1366 and 1920 widths |
| U7 | How Excel renders a nested `box` (row stacking inside a column) even though the schema permits it | Schema legality is proven (F26); the Office gate checks the rendered rows. If the render is unacceptable, §5.3.2's one-edit fallback restores flat boxes |

---

## 3. Microsoft guidance summary

The Office RibbonX schema is documented as [MS-CUSTOMUI] and surfaced on Microsoft Learn through the Open XML SDK class pages. Microsoft's *human-factors* guidance for ribbons is published as the Windows UX "Ribbons" page; Microsoft's *add-in command* limits are published in the Office Add-ins design guidance. All three are first-party and are used below; where guidance is written for a neighbouring technology (Windows Ribbon Framework, Office Add-ins manifest) that is stated.

### 3.1 Layout fundamentals

- A ribbon organises commands into **groups** on a horizontal strip, and related groups into **tabs** (Ribbon overview, VSTO).
- Office describes the ribbon as dynamic: groups scale down as window width shrinks, then collapse to a drop-down, then a scroll slider appears. The documented sequence for add-in command groups is: small icons with labels → small icons only → the group becomes a drop-down menu plus a scroll slider. Groups must be designed to "collapse gracefully".
- Recommended object limits (Office Add-ins design guidance): **seven visible tabs**, **six groups per tab**, **seven commands per group**, **70 visible commands on the ribbon**; above 70, use galleries, drop-downs or dialogs for overflow. These are recommendations, not schema limits.
- The Windows UX ribbon guidance says: use a **maximum of seven groups**; place the most commonly used groups in the most prominent locations with a logical group order; do not scale a single-button group to a pop-up icon.

### 3.2 Control choice and `size`

- `size` is `large` or `normal` (`SizeValues`). If neither `size` nor `getSize` is present, the control defaults to normal.
- `size` is declared on `button`, `toggleButton`, `splitButton`, `gallery`, `menu` and `dynamicMenu`. It is **not** declared on `editBox` or `comboBox`; the design therefore leaves every edit box and combo at normal size.
- `dropDown` and `checkBox` cannot be menu children, so any control that must stay a drop-down or a check box needs a group-level row rather than a menu row. This is the single biggest constraint on how far the tab can be condensed.
- Sizing should express frequency and importance, not uniformity: the most frequently used command in a group is larger than its neighbours.

### 3.3 `splitButton` specifics

- `CT_SplitButton` contains exactly one primary child — `button` **or** `toggleButton` — followed by one `menu`. The current XML follows this and so does every proposal here.
- `size` is declared on the splitButton itself. The children are not sized; the primary inherits the split's size.
- `menuSeparator` is a legal child of the split's menu (the menu is a `CT_MenuRegular`, whose children include `menuSeparator`).
- `getEnabled` may be declared on the splitButton and independently on the primary and on each menu item; `getVisible`, `getLabel`, `getImage`, `getKeytip`, `tag` and the `insertAfterMso`/`insertBeforeMso` family follow the same per-element rules as any control.
- Human-factors guidance: split buttons consolidate variations of a command while keeping the most frequent variation direct.
- Practical constraint from this repository's live experience: a split container should carry the same gate as its primary, or the arrow stays live beside a disabled primary (owner report 2026-12-02, `RibbonState.cs:291`).

### 3.4 Extensibility mechanics used by this plan

- `onAction` binds by name; the parameter list is fixed per element type (`button`: control; `toggleButton`: control + pressed; `dropDown`: control + id + index; `editBox`: control + text).
- `getVisible`, `getEnabled`, `getPressed`, `getLabel`, `getImage`, `getScreentip`, `getSupertip`, `getKeytip`, `getSize` are delegate attributes resolved by name on the ribbon class.
- `screentip` and `supertip` are mutually exclusive with their `get*` counterparts; `supertip` renders as the Enhanced ScreenTip.
- `keytip` is a short string shown by Alt; the Windows UX guidance describes one- or two-letter access keys.
- `tag` is an arbitrary string passed to callbacks; this repository deliberately does not use it for glyph identity (ADR-0063 rejected that).
- Dynamic item lists use `getItemCount`, `getItemID`, `getItemLabel`, `getItemImage` (and `getItemScreentip`/`getItemSupertip`); this repository already uses the first four on its drop-downs.
- `insertAfterMso`/`insertBeforeMso` position a control relative to a built-in control; when absent, controls appear in XML order. This plan relies only on XML order inside a custom tab.

### 3.5 Human factors

- Present each command on **one** tab; avoid duplicate paths.
- Within a group, order commands logically **and** give preference to the most frequent; large-icon commands generally precede small-icon commands to aid scanning.
- Avoid placing destructive commands next to frequently used ones.
- Use separators to mark strongly related or mutually exclusive sets.
- Provide icons for all ribbon controls except drop-downs, check boxes and radio buttons; use unique icons; ensure icons are visible against the ribbon background and in high-contrast mode.
- Label commands with self-explanatory labels; keep tooltips supplementary.
- Use split buttons to consolidate variations without losing directness.

### 3.6 Icon sizes

- At 96 dpi a **small** ribbon image is **16×16 px** and a **large** image is **32×32 px**; both scale linearly with dpi (20/40 at 120 dpi, 24/48 at 144 dpi, 32/64 at 192 dpi).
- Missing images: `imageMso` fails silently (this repository has a dedicated checker for that legacy path); a `getImage` callback that returns null renders no icon rather than failing the ribbon. The repository's glyph gate exists precisely because a missing or wrong-sized asset is otherwise invisible.

### 3.7 Sources

| Claim area | Page title | URL |
|---|---|---|
| Ribbon = tabs, groups, controls | Ribbon overview (VSTO) | https://learn.microsoft.com/visualstudio/vsto/ribbon-overview?view=visualstudio |
| RibbonX markup and callbacks | Overview of the Office Fluent ribbon | https://learn.microsoft.com/office/vba/library-reference/concepts/overview-of-the-office-fluent-ribbon |
| Managed COM add-in RibbonX | Customize the Office Fluent ribbon by using a managed COM add-in | https://learn.microsoft.com/office/vba/library-reference/concepts/customize-the-office-fluent-ribbon-by-using-a-managed-com-add-in |
| `CT_SplitButton` children, `size`, `id`/`idQ`/`idMso` | SplitButton class (Office2010.CustomUI) | https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.splitbutton?view=openxml-3.0.1 |
| `CT_SplitButtonRegular` child sequence | SplitButtonRegular class | https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.splitbuttonregular?view=openxml-3.0.1 |
| `size` values | SizeValues enum | https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.sizevalues?view=openxml-3.0.1 |
| `size` on button | Button.Size property | https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.button.size?view=openxml-3.0.1 |
| `size` on toggleButton | ToggleButton.Size property | https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.togglebutton.size?view=openxml-3.0.1 |
| `size` on splitButton | SplitButton.Size property | https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.splitbutton.size?view=openxml-3.0.1 |
| `size` on gallery | Gallery.Size property | https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.gallery.size?view=openxml-3.0.1 |
| `size` on menu | Menu class | https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.menu?view=openxml-3.0.1 |
| Menu children incl. `menuSeparator`; no `dropDown`/`editBox` | MenuRegular class | https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.menuregular?view=openxml-3.0.1 |
| Menu separator semantics and `title` | MenuSeparator class | https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.menuseparator?view=openxml-3.0.1 |
| EditBox has no `size` | EditBox class | https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.editbox?view=openxml-3.0.1 |
| ComboBox has no `size` | ComboBox class | https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.combobox?view=openxml-3.0.1 |
| Box container and `boxStyle` | Box class | https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.box?view=openxml-3.0.1 |
| `boxStyle` values | BoxStyleValues enum | https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.boxstylevalues?view=openxml-3.0.1 |
| Group/command/tab limits; resize sequence | Add-in commands (design) | https://learn.microsoft.com/office/dev/add-ins/design/add-in-commands |
| Ribbon human factors | Windows 7 Ribbons (UX guide) | https://learn.microsoft.com/windows/win32/uxguide/cmd-ribbons |
| 16/32 px image sizes and dpi scaling | Specifying Ribbon Image Resources | https://learn.microsoft.com/windows/win32/windowsribbon/windowsribbon-imageformats |
| Group scaling through size definitions | Customizing a Ribbon Through Size Definitions and Scaling Policies | https://learn.microsoft.com/windows/win32/windowsribbon/windowsribbon-templates |

### 3.8 Guidance provenance (revision 2)

The review could not reach the Microsoft pages in its session and said so. This revision re-attempted the lookup with `microsoft_docs_search` on 2026-12-08 and **the pages were reachable**. Each construct the design depends on is classified below:

- **(a)** confirmed by a cited Microsoft page opened in this revision;
- **(b)** verified by shipped precedent — the construct already loads in Excel in this repository's own [`Ribbon.xml`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:1);
- **(c)** unverified.

**The design may depend only on (a) or (b).** Anything in (c) is excluded from the design or moved behind the §5.3.2 fallback.

| Claim the design depends on | Status | Evidence |
|---|---|---|
| `box` may be a child of `box` | **(a)** | Microsoft Learn, "Box Class" (DocumentFormat.OpenXml.Office2010.CustomUI), §2.3.23 CT_Box; child list includes `box: A CT_Box element`; "Referenced by: CT_Box, CT_Group"; schema group `EG_Controls` with `maxOccurs="1000"`. <https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.box?view=openxml-3.0.1> |
| `size` on `splitButton` | **(a) and (b)** | SplitButton class page: `size` is an `ST_Size` attribute on CT_SplitButton (`AG_SizeAttributes`). Shipped nine times, e.g. [`Ribbon.xml:31`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:31), pinned at [`GanttRibbonXmlTests.cs:170`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:170) |
| `splitButton` = one `button` or `toggleButton`, then one `menu` | **(a) and (b)** | SplitButtonRegular page schema sequence (`xsd:choice` of button/toggleButton, then `menu`). Shipped at [`Ribbon.xml:31-47`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:31); pinned at [`AddRowRibbonTests.cs:42-43`](../tests/GanttCreator.AddIn.Tests/AddRowRibbonTests.cs:42) |
| `menuSeparator` inside a `menu`, including a split's menu | **(a) and (b)** | Menu class page child list includes `menuSeparator`. Shipped at [`Ribbon.xml:34`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:34) inside `mnuAddActivity` inside `spbAddActivity` |
| `menuSeparator` may carry an `id` | **(b)** | [`Ribbon.xml:34`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:34); id uniqueness enforced by [`GanttRibbonXmlTests.cs:560`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:560) |
| `getEnabled` independently on a `splitButton`, its primary, and a menu row | **(a) and (b)** | SplitButton and Menu pages both document `getEnabled`. Shipped: container [`Ribbon.xml:117`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:117), menu row [`Ribbon.xml:41`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:41) |
| `dropDown`, `comboBox` and `editBox` cannot be menu children | **(a)** | Menu class page child list: `control`, `button`, `checkBox`, `gallery`, `toggleButton`, `menuSeparator`, `splitButton`, `menu`, `dynamicMenu` — no `dropDown`, `comboBox` or `editBox`. This constraint drives the design's use of buttons in menus |
| `size` is not declared on `editBox` | **(a)** | EditBox class page: CT_EditBox extends CT_Control and adds `maxLength`, `getText`, `onChange`, `sizeString` only; no `AG_SizeAttributes`. <https://learn.microsoft.com/dotnet/api/documentformat.openxml.office2010.customui.editbox?view=openxml-3.0.1> |
| `size` on `dropDown` | **(c) — unverified, and unused** | No Microsoft page confirming it was opened; no shipped `dropDown` carries `size`. The design never places `size` on a `dropDown` |
| `size` on `comboBox` | **(c) — unverified, and unused** | The document contains no `comboBox`; the design adds none |
| Group overflow / collapse behaviour (groups degrade before a scrollbar) | **(c) for RibbonX COM add-ins** | The Microsoft "Add-in commands" page describes Office Add-ins groups, a neighbouring technology. The design does not encode a collapse order; the absolute fit is measured live (§9.5) |
| `boxStyle` omitted means horizontal; `vertical`/`horizontal` values | **(a) and (b)** | Box page: "If this attribute is omitted, the child controls are laid out horizontally." Shipped `boxStyle="vertical"` at [`Ribbon.xml:152`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:152) and `"horizontal"` at [`:92`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:92) |

Nothing in group (c) is load-bearing. If a future revision wants a large `dropDown`, it needs a Microsoft citation first.

---

## 4. Current-state inventory

### 4.1 Where the surface lives

| Artefact | Path | Role |
|---|---|---|
| RibbonX document | [`src/GanttCreator.AddIn/RibbonResources/Ribbon.xml`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:1) | The entire surface; 315 lines, one tab, 11 groups |
| Resource wiring | [`src/GanttCreator.AddIn/RibbonResources.resx`](../src/GanttCreator.AddIn/RibbonResources.resx) → [`RibbonResources.Designer.cs`](../src/GanttCreator.AddIn/RibbonResources.Designer.cs) | `ResXFileRef`; never a C# string literal (architecture rule) |
| Ribbon entry | [`GanttRibbon.cs`](../src/GanttCreator.AddIn/GanttRibbon.cs:21) | `GetCustomUI`, `OnLoad`, command callbacks |
| Callback bodies | [`GanttRibbon.Callbacks.cs`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:7) | Getters, dropdown/edit-box handlers, toggles |
| Control ids | [`RibbonControlIds.cs`](../src/GanttCreator.AddIn/RibbonControlIds.cs:14) | Single source for gated ids and group ids |
| Gating truth tables | [`RibbonState.cs`](../src/GanttCreator.AddIn/RibbonState.cs:259) | `IsEnabled` (fail-open) and `IsVisible` (fail-closed) |
| State service | [`RibbonStateService.cs`](../src/GanttCreator.AddIn/RibbonStateService.cs) | Snapshot capture, invalidation, settings writes |
| Glyph catalogue | [`RibbonGlyphCatalog.g.cs`](../src/GanttCreator.AddIn/RibbonGlyphCatalog.g.cs) | Generated; the glyph gate compares it to the XML |

### 4.2 Gating vocabulary used in the tables

Two different callbacks are involved, and the tables below never conflate them.

- **`getVisible`** is declared on groups only. It is answered by `RibbonState.IsVisible`, which is **fail-closed**: an unknown group id is hidden ([`RibbonState.cs:427`](../src/GanttCreator.AddIn/RibbonState.cs:427)).
- **`getEnabled`** is declared on controls (and, in this revision, on split containers). It is answered by `RibbonStateService.GetEnabled`, which delegates to `RibbonState.IsEnabled` and is **fail-open** for unknown ids ([`RibbonStateService.State.cs:1084`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:1084), [`RibbonState.cs:259`](../src/GanttCreator.AddIn/RibbonState.cs:259)).

| Token | Meaning (from `RibbonState.IsEnabled` unless marked) |
|---|---|
| `W` | `HasActiveWorkbook` |
| `W+S+G` | `HasActiveWorkbook && SheetInitialised && ActiveSheetIsGanttSheet` |
| `READY+G` | `Mode == RibbonMode.Ready && ActiveSheetIsGanttSheet` |
| `LogAvailable` | The snapshot fact `LogAvailable` — the rolling log exposes an active file path. Not a workbook fact |
| `!auto` | Dedicated getters `GetPlotStartDateEnabled` / `GetPlotFinishDateEnabled` (snapshot: `W+S+G` and the matching Auto box is unchecked) |
| `dedicated getter` | The named `RibbonStateService.Get*` method, outside the shared truth table: `GetMarginEnabled`, `GetMarginCmEnabled`, `GetSizeWidthCmEnabled`, `GetUndoPasteEnabled` |
| `—` | No `getEnabled`; inherits the container's state (a menu row inherits its menu's container; an untagged control falls through fail-open) |

### 4.3 Control inventory, group by group

**Group 1 — `grpGetStarted` "Get started"** (visible `Mode == FirstRun`)

| id | type | size | label | callback | gate | purpose |
|---|---|---|---|---|---|---|
| `btnInitialiseSheet` | button | large | Initialise sheet | `OnInitialiseSheetClick` | `W` | Create table, chart area, configuration |

**Group 2 — `grpData` "Data"** (visible `Mode != FirstRun`)

| id | type | size | label | callback | gate | purpose |
|---|---|---|---|---|---|---|
| `spbAddActivity` | splitButton | large | — | — | `W+S+G` | Add-activity family container |
| `btnAddActivity` | button (primary) | — | `getLabel` = catalogue display name of the remembered activity type | `OnAddActivityClick` | `W+S+G` | Add the remembered activity type |
| `mnuAddActivity` | menu | — | — | — | — | Activity menu (3 titled separators) |
| `entAsPlannedActivity` | button | — | `getLabel` catalogue | `OnAddEntityClick` | — | Add As-Planned Activity |
| `entAsBuiltActivity` | button | — | `getLabel` catalogue | `OnAddEntityClick` | — | Add As-Built Activity |
| `entBaselineActivity` | button | — | `getLabel` catalogue | `OnAddEntityClick` | — | Add Baseline Activity |
| `entCustomActivity` | button | — | `getLabel` catalogue | `OnAddEntityClick` | — | Add Custom Activity |
| `entDelayEvent` | button | — | `getLabel` catalogue | `OnAddEntityClick` | — | Add Delay |
| `entCriticalInterval` | button | — | `getLabel` catalogue | `OnAddEntityClick` | `W+S+G` + eligible parent | Add Critical Interval |
| `entAsPlannedProcurement` | button | — | `getLabel` catalogue | `OnAddEntityClick` | — | Add planned procurement |
| `entAsBuiltProcurement` | button | — | `getLabel` catalogue | `OnAddEntityClick` | — | Add actual procurement |
| `entBaselineProcurement` | button | — | `getLabel` catalogue | `OnAddEntityClick` | — | Add baseline procurement |
| `spbAddMilestone` | splitButton | large | — | — | `W+S+G` | Add-milestone family container |
| `btnAddMilestone` | button (primary) | — | `getLabel` catalogue | `OnAddMilestoneClick` | `W+S+G` | Add the remembered milestone type |
| `mnuAddMilestone` | menu | — | — | — | — | Milestone menu |
| `entAsPlannedMilestone` | button | — | `getLabel` catalogue | `OnAddEntityClick` | — | Add As-Planned Milestone |
| `entAsBuiltMilestone` | button | — | `getLabel` catalogue | `OnAddEntityClick` | — | Add As-Built Milestone |
| `entBaselineMilestone` | button | — | `getLabel` catalogue | `OnAddEntityClick` | — | Add Baseline Milestone |
| `entCriticalMilestone` | button | — | `getLabel` catalogue | `OnAddEntityClick` | — | Add Critical Milestone |
| `entCustomMilestone` | button | — | `getLabel` catalogue | `OnAddEntityClick` | — | Add Custom Milestone |
| `spbAddElements` | splitButton | large | — | — | `W+S+G` | Element/structural family container |
| `btnAddDelineator` | button (primary) | — | `getLabel` catalogue | `OnAddDelineatorClick` | `W+S+G` | Add the remembered element type |
| `mnuAddElements` | menu | — | — | — | — | Element menu |
| `entDelineator` | button | — | `getLabel` catalogue | `OnAddEntityClick` | — | Add Delineator |
| `entSpacer` | button | — | `getLabel` catalogue | `OnAddEntityClick` | — | Add Spacer |
| `entSplitter` | button | — | `getLabel` catalogue | `OnAddEntityClick` | — | Add Splitter |
| `spbPasteActivities` | splitButton | large | — | — | `W+S+G` | Paste container |
| `btnPasteActivities` | button (primary) | — | Paste activities | `OnPasteActivitiesClick` | `W+S+G` | Silent paste, preview only when ambiguous |
| `mnuPasteActivities` | menu | — | — | — | — | Paste menu (1 item today) |
| `btnPasteWithPreview` | button | — | Paste with preview... | `OnPasteWithPreviewClick` | `W+S+G` | Force the preview dialog |
| `btnRemove` | button | large | Remove | `OnRemoveClick` | `W+S+G` + body row | Delete the selected row, re-home children |
| `btnUndoPaste` | button | normal | Undo paste | `OnUndoPasteClick` | `GetUndoPasteEnabled` | Delete the last pasted, unchanged block |

**Group 3 — `grpOutline` "Outline"** (visible `Mode != FirstRun`)

| id | type | size | label | callback | gate | purpose |
|---|---|---|---|---|---|---|
| `boxOutlineRow1` | box (horizontal) | — | — | — | — | Promote/Demote row |
| `btnPromoteToParent` | button | normal | Promote | `OnPromoteToParentClick` | `W+S+G` + `CanPromote` | Move row to top level |
| `btnDemoteToChild` | button | normal | Demote | `OnDemoteToChildClick` | `W+S+G` + `CanDemote` | Move row under the group above |
| `boxOutlineRow2` | box (horizontal) | — | — | — | — | Up/Down row |
| `btnMoveUp` | button | normal | Up | `OnMoveUpClick` | `W+S+G` + `CanMoveUp` | Swap with the row above |
| `btnMoveDown` | button | normal | Down | `OnMoveDownClick` | `W+S+G` + `CanMoveDown` | Swap with the row below |
| `boxOutlineRow3` | box (horizontal) | — | — | — | — | Expand/Collapse row |
| `btnExpandAllGroups` | button | normal | Expand all | `OnExpandAllGroupsClick` | `W+S+G` + `HasGroups` | Expand every outline group |
| `btnCollapseAllGroups` | button | normal | Collapse all | `OnCollapseAllGroupsClick` | `W+S+G` + `HasGroups` | Collapse every outline group |

**Group 4 — `grpColumns` "Columns"** (visible `Mode != FirstRun`)

| id | type | size | label | callback | gate | purpose |
|---|---|---|---|---|---|---|
| `spbColumnVisibility` | splitButton | large | — | — | `W+S+G` | Column-visibility container |
| `btnColumnVisibilityAll` | button (primary) | — | `getLabel` = Hide all / Show all | `OnColumnVisibilityToggleAll` | — | Toggle all six columns |
| `mnuColumnVisibility` | menu | — | — | — | — | Per-column menu |
| `colType` | button | — | `getLabel` state | `OnColumnVisibilityToggle` | — | Toggle Type |
| `colActivityID` | button | — | `getLabel` state | `OnColumnVisibilityToggle` | — | Toggle Activity ID |
| `colDescription` | button | — | `getLabel` state | `OnColumnVisibilityToggle` | — | Toggle Description |
| `colStart` | button | — | `getLabel` state | `OnColumnVisibilityToggle` | — | Toggle Start |
| `colFinish` | button | — | `getLabel` state | `OnColumnVisibilityToggle` | — | Toggle Finish |
| `colDuration` | button | — | `getLabel` state | `OnColumnVisibilityToggle` | — | Toggle Duration |

**Group 5 — `grpLabels` "Labels"** (visible `Mode != FirstRun`)

| id | type | size | label | callback | gate | purpose |
|---|---|---|---|---|---|---|
| `btnChartTitle` | button | normal | Chart title... | `OnChartTitleClick` | `W+S+G` | Edit the chart title |
| `boxDescriptionLabel` | box (horizontal) | — | — | — | — | Description-label row |
| `lblDescriptionLabel` | labelControl | — | Description | — | — | Caption |
| `ddnDescriptionLabel` | dropDown | normal | — | `OnDescriptionLabelChange` (dynamic items) | `W+S+G` + one body row | Per-row description-label position |
| `boxDateLabel` | box (horizontal) | — | — | — | — | Date-label row |
| `lblDateLabel` | labelControl | — | Date | — | — | Caption |
| `ddnDateLabel` | dropDown | normal | — | `OnDateLabelChange` (dynamic items) | `W+S+G` + one body row | Which-date, or the delineator corner |

**Group 6 — `grpStyleTheme` "Style"** (visible `Mode != FirstRun`)

| id | type | size | label | callback | gate | purpose |
|---|---|---|---|---|---|---|
| `boxCustomStyle` | box (vertical) | — | — | — | — | Stack |
| `btnThemeSettings` | button | normal | Theme settings... | `OnThemeSettingsClick` | `W+S+G` | Entity styles, chrome, custom styles |
| `lblCustomStyle` | labelControl | — | Custom style: | — | — | Caption |
| `ddnCustomStyle` | dropDown | normal | — | `OnCustomStyleChange` (dynamic items) | `W+S+G` + style-key row + ≥1 custom key | Assign a custom style to the row |

**Group 7 — `grpPlotArea` "Chart"** (visible `Mode != FirstRun`)

| id | type | size | label | callback | gate | purpose |
|---|---|---|---|---|---|---|
| `boxPlotStart` | box (horizontal) | — | — | — | — | Start row |
| `lblPlotStartDate` | labelControl | — | Start | — | — | Caption |
| `edtPlotStartDate` | editBox | normal | — | `OnPlotStartDateChange` | `GetPlotStartDateEnabled` (`!auto`) | Explicit start date |
| `btnPlotStartCalendar` | button | normal | Start date (`showLabel=false`) | `OnPlotStartCalendarClick` | `!auto` | Calendar picker |
| `chkPlotStartAuto` | checkBox | normal | Auto | `OnPlotStartAutoClick` | `W+S+G` | Derive start from data |
| `boxPlotFinish` | box (horizontal) | — | — | — | — | Finish row |
| `lblPlotFinishDate` | labelControl | — | Finish | — | — | Caption |
| `edtPlotFinishDate` | editBox | normal | — | `OnPlotFinishDateChange` | `GetPlotFinishDateEnabled` (`!auto`) | Explicit finish date |
| `btnPlotFinishCalendar` | button | normal | Finish date (`showLabel=false`) | `OnPlotFinishCalendarClick` | `!auto` | Calendar picker |
| `chkPlotFinishAuto` | checkBox | normal | Auto | `OnPlotFinishAutoClick` | `W+S+G` | Derive finish from data |
| `boxPlotTimeScale` | box (horizontal) | — | — | — | — | Scale row |
| `lblPlotTimeScale` | labelControl | — | Scale | — | — | Caption |
| `ddnPlotTimeScale` | dropDown | normal | — | `OnTimeScaleChange` (4 static items) | `W+S+G` | Month MM/MMM, Quarter, Week |
| `spbDurationMode` | splitButton | large | — | — | `W+S+G` | Duration container |
| `btnDurationMode` | button (primary) | — | `getLabel` = Calendar days / Working days | `OnDurationModePrimaryClick` | `W+S+G` | Switch mode |
| `mnuDurationMode` | menu | — | — | — | — | Mode menu |
| `btnDurationCalendar` | toggleButton | — | Calendar days (n c/d) | `OnDurationModeClick` | `W+S+G` | Calendar-day mode |
| `btnDurationWorking` | toggleButton | — | Working days (n w/d) | `OnDurationModeClick` | `W+S+G` | Working-day mode |
| `btnWorkDaySettings` | button | — | Work day settings... | `OnWorkdaySettingsClick` | `W+S+G` | Working-calendar editor |

**Group 8 — `grpPlotSize` "Size"** (visible `Mode != FirstRun`)

| id | type | size | label | callback | gate | purpose |
|---|---|---|---|---|---|---|
| `boxSizePreset` | box (horizontal) | — | — | — | — | Size row |
| `lblSize` | labelControl | — | Size | — | — | Caption |
| `ddnSize` | dropDown | normal | — | `OnSizeChange` (5 items) | `W+S+G` | A4 portrait/landscape, 16:9, 4:3, Custom |
| `boxMargin` | box (horizontal) | — | — | — | — | Margin row |
| `lblMargin` | labelControl | — | Margin | — | — | Caption |
| `ddnMargin` | dropDown | normal | — | `OnMarginChange` (4 items) | `GetMarginEnabled` | Narrow/Normal/Wide/Custom |
| `edtMarginCm` | editBox | normal | — | `OnMarginCmChange` | `GetMarginCmEnabled` | Custom margin in cm |
| `lblMarginUnit` | labelControl | — | cm | — | — | Unit |
| `boxPlotDimensions` | box (horizontal) | — | — | — | — | Measure row |
| `lblSizeWidth` | labelControl | — | Width | — | — | Caption |
| `edtSizeWidthCm` | editBox | normal | — | `OnSizeWidthCmChange` | `GetSizeWidthCmEnabled` | Width, editable in Custom |
| `lblSizeWidthUnit` | labelControl | — | cm | — | — | Unit |
| `lblPlotHeight` | labelControl | — | `getLabel` = "H nn.nn cm" | — | — | Measured height readout |

**Group 9 — `grpSheet` "Sheet"** (visible `Mode != FirstRun`)

| id | type | size | label | callback | gate | purpose |
|---|---|---|---|---|---|---|
| `spbRefresh` | splitButton | large | — | — | `W+S+G` | Refresh container |
| `btnRefreshSheet` | button (primary) | — | Refresh chart | `OnRefreshSheetClick` | `W+S+G` | Full validation and rebuild |
| `mnuRefresh` | menu | — | — | — | — | Refresh menu |
| `btnToggleAutoRefresh` | toggleButton | — | `getLabel` on/off | `OnToggleAutoRefreshClick` | `W+S+G` | Persisted auto-refresh switch |
| `boxSheetStack` | box (vertical) | — | — | — | — | Maintenance stack |
| `btnWarnings` | button | normal | Warnings... | `OnWarningsClick` | `W+S+G` | Read-only warnings list |
| `btnToggleCellLock` | toggleButton | normal | `getLabel` locked/unlocked | `OnToggleCellLockClick` | `W+S+G` | Lock cells outside the table |
| `btnToggleChartLock` | toggleButton | normal | `getLabel` locked/unlocked | `OnToggleChartLockClick` | `W+S+G` | Lock chart shapes |
| `btnDuplicateChart` | button | normal | Duplicate chart | `OnDuplicateChartClick` | `READY+G` | Copy the chart sheet with a new identity |
| `spbFix` | splitButton | large | — | — | `W` | Repair container |
| `btnRepairConfig` | button (primary) | — | Repair | `OnRepairConfigClick` | `W` | Inspect and repair the configuration |
| `mnuFix` | menu | — | — | — | — | Repair menu |
| `btnValidateSheet` | button | — | Validate | `OnValidateSheetClick` | `W` | Validate and annotate the table |

**Group 10 — `grpExport` "Export"** (visible `Mode == Ready`)

| id | type | size | label | callback | gate | purpose |
|---|---|---|---|---|---|---|
| `btnCopyEditable` | button | large | Copy editable | `OnCopyEditableClick` | `READY+G` | Copy the chart as one editable shape group |
| `btnSendToPowerPoint` | button | large | Send to PowerPoint | `OnSendToPowerPointClick` | `READY+G` | Paste the same group on the active slide |
| `spbExportPng` | splitButton | large | — | — | `READY+G` | PNG container |
| `btnExportPng` | button (primary) | — | `getLabel` target | `OnExportPngClick` | `READY+G` | Copy or save the PNG |
| `mnuExportPng` | menu | — | — | — | — | Target menu |
| `btnExportPngTargetClipboard` | toggleButton | — | Copy to clipboard | `OnExportPngTargetClick` | `READY+G` | Clipboard target |
| `btnExportPngTargetFile` | toggleButton | — | Save to file | `OnExportPngTargetClick` | `READY+G` | File target |

**Group 11 — `grpDiagnostics` "Diagnostics"** (visible always)

| id | type | size | label | callback | gate | purpose |
|---|---|---|---|---|---|---|
| `btnDiagnostics` | button | normal | Diagnostics | `OnDiagnosticsClick` | `W` | Version, Office build, bitness, log link |
| `btnOpenLog` | button | normal | Open log file | `OnOpenLogClick` | `LogAvailable` | Open the rolling log |

#### 4.3.1 KeyTips by control id

Every command-bearing control carries one, and they are unique case-insensitively (F15). Only one menu carries a keytip (`mnuColumnVisibility` = `CO`); menu rows inherit their parent menu's path.

| Keytip | id | Keytip | id | Keytip | id |
|---|---|---|---|---|---|
| `I` | `btnInitialiseSheet` | `AA` | `btnAddActivity` | `APA` | `entAsPlannedActivity` |
| `ABA` | `entAsBuiltActivity` | `BLA` | `entBaselineActivity` | `CUA` | `entCustomActivity` |
| `DLY` | `entDelayEvent` | `CRI` | `entCriticalInterval` | `APP` | `entAsPlannedProcurement` |
| `ABP` | `entAsBuiltProcurement` | `BLP` | `entBaselineProcurement` | `AM` | `btnAddMilestone` |
| `APM` | `entAsPlannedMilestone` | `ABM` | `entAsBuiltMilestone` | `BLM` | `entBaselineMilestone` |
| `CRM` | `entCriticalMilestone` | `CUM` | `entCustomMilestone` | `AD` | `btnAddDelineator` |
| `DEL` | `entDelineator` | `SPA` | `entSpacer` | `SPL` | `entSplitter` |
| `PA` | `btnPasteActivities` | `PP` | `btnPasteWithPreview` | `X` | `btnRemove` |
| `UP` | `btnUndoPaste` | `P` | `btnPromoteToParent` | `E` | `btnDemoteToChild` |
| `U` | `btnMoveUp` | `N` | `btnMoveDown` | `G` | `btnExpandAllGroups` |
| `C` | `btnCollapseAllGroups` | `CA` | `btnColumnVisibilityAll` | `1` | `colType` |
| `2` | `colActivityID` | `3` | `colDescription` | `4` | `colStart` |
| `5` | `colFinish` | `6` | `colDuration` | `H` | `btnChartTitle` |
| `DL` | `ddnDescriptionLabel` | `DT` | `ddnDateLabel` | `T` | `btnThemeSettings` |
| `CS` | `ddnCustomStyle` | `SD` | `edtPlotStartDate` | `SC` | `btnPlotStartCalendar` |
| `SA` | `chkPlotStartAuto` | `FD` | `edtPlotFinishDate` | `FC` | `btnPlotFinishCalendar` |
| `FA` | `chkPlotFinishAuto` | `K` | `ddnPlotTimeScale` | `DU` | `btnDurationMode` |
| `DA` | `btnDurationCalendar` | `DW` | `btnDurationWorking` | `WD` | `btnWorkDaySettings` |
| `SZ` | `ddnSize` | `M` | `ddnMargin` | `MC` | `edtMarginCm` |
| `SW` | `edtSizeWidthCm` | `F` | `btnRefreshSheet` | `AT` | `btnToggleAutoRefresh` |
| `WN` | `btnWarnings` | `CL` | `btnToggleCellLock` | `LK` | `btnToggleChartLock` |
| `DC` | `btnDuplicateChart` | `R` | `btnRepairConfig` | `QV` | `btnValidateSheet` |
| `CP` | `btnCopyEditable` | `SP` | `btnSendToPowerPoint` | `PE` | `btnExportPng` |
| `PC` | `btnExportPngTargetClipboard` | `PF` | `btnExportPngTargetFile` | `D` | `btnDiagnostics` |
| `L` | `btnOpenLog` | | | | |

### 4.4 Callback table (implementation → command)

All callbacks are on `GanttRibbon`; command bodies live in `src/GanttCreator.AddIn/*Command.cs` or `RibbonStateService`.

| Callback | Kind | Drives |
|---|---|---|
| `OnLoad` | lifecycle | `RibbonStateService.SetRibbon` + `SetChartLocator` + `Activate` |
| `OnInitialiseSheetClick` | action | `InitialiseSheetCommand.RunForExcel` |
| `OnAddActivityClick` / `OnAddMilestoneClick` / `OnAddDelineatorClick` | action | `AddRowCommand.RunForExcel(PrimaryAddType(family))` |
| `OnAddEntityClick` | action | `AddRowCommand.RunForExcel(type)` after `RememberAddedType` |
| `OnPasteActivitiesClick` / `OnPasteWithPreviewClick` | action | `PasteActivitiesCommand.RunForExcel(forcePreview: false/true)` |
| `OnUndoPasteClick` | action | `UndoPasteCommand.RunForExcel` |
| `OnRemoveClick` | action | `RemoveCommand.RunForExcel` |
| `OnPromoteToParentClick` / `OnDemoteToChildClick` | action | `PromoteToParentCommand` / `DemoteToChildCommand` |
| `OnMoveUpClick` / `OnMoveDownClick` | action | `MoveUpCommand` / `MoveDownCommand` |
| `OnExpandAllGroupsClick` / `OnCollapseAllGroupsClick` | action | `CollapseGroupsCommand.RunForExcel(Expand/Collapse)` |
| `OnColumnVisibilityToggle` | action | `RibbonStateService.ToggleColumnVisibility` |
| `OnColumnVisibilityToggleAll` | action | `RibbonStateService` toggle-all |
| `OnChartTitleClick` | action | `RibbonStateService.ShowChartTitleDialog` then refresh |
| `OnThemeSettingsClick` | action | `RibbonStateService.ShowThemeSettingsDialog` then refresh |
| `OnDescriptionLabelChange` | action | `RibbonStateService.SetDescriptionLabelPosition` |
| `OnDateLabelChange` | action | `RibbonStateService` date-label setter |
| `OnCustomStyleChange` | action | `RibbonStateService.SetCustomStyleKey` |
| `OnPlotStartDateChange` / `OnPlotFinishDateChange` | action | `RibbonStateService.SetPlotStartDate` / `SetPlotFinishDate` |
| `OnPlotStartAutoClick` / `OnPlotFinishAutoClick` | action | `RibbonStateService.SetPlotStartAuto` / `SetPlotFinishAuto` |
| `OnPlotStartCalendarClick` / `OnPlotFinishCalendarClick` | action | `RibbonStateService.PickPlotStartDate` / `PickPlotFinishDate` |
| `OnTimeScaleChange` | action | `RibbonStateService.SetTimeScale(scale, format)` |
| `OnDurationModePrimaryClick` | action | `RibbonStateService.SetDurationMode(other)` |
| `OnDurationModeClick` | action | `RibbonStateService.SetDurationMode` (or repaint when unpressed) |
| `OnWorkdaySettingsClick` | action | `RibbonStateService.ShowWorkdaySettingsDialog` |
| `OnSizeChange` | action | `RibbonStateService.SetCustomSizeMode` / `SetPreset` |
| `OnMarginChange` | action | `RibbonStateService.SetMargin` |
| `OnMarginCmChange` | action | `RibbonStateService.SetMarginCm` |
| `OnSizeWidthCmChange` | action | `RibbonStateService.SetSizeWidthCm` |
| `OnRefreshSheetClick` | action | `RefreshSheetCommand.RunForExcel` |
| `OnToggleAutoRefreshClick` | action | `RibbonStateService.SetAutoRefresh(pressed)` |
| `OnWarningsClick` | action | `RibbonStateService.ShowWarningsPanel` |
| `OnToggleCellLockClick` / `OnToggleChartLockClick` | action | `ToggleCellLockCommand` / `ToggleChartLockCommand` |
| `OnDuplicateChartClick` | action | `DuplicateChartCommand.RunForExcel` |
| `OnRepairConfigClick` | action | `RepairConfigCommand.RunForExcel` |
| `OnValidateSheetClick` | action | `ValidateSheetCommand.RunForExcel` |
| `OnCopyEditableClick` | action | `CopyEditableCommand.RunForExcel` |
| `OnSendToPowerPointClick` | action | `SendToPowerPointCommand.RunForExcel` |
| `OnExportPngClick` / `OnExportPngTargetClick` | action | `ExportPngCommand.RunForExcel` / target switch |
| `OnDiagnosticsClick` | action | `DiagnosticsService.ShowDiagnostics` |
| `OnOpenLogClick` | action | `DiagnosticsService.OpenLogFile` |
| `GetEnabled` / `GetVisible` | getter | `RibbonStateService` snapshot truth tables |
| `GetGlyph` | getter | `RibbonGlyphAssets.ForControl` |
| `GetUndoPasteEnabled` | getter | `PasteUndoSession` armed ids |
| `GetAddEntityPrimaryLabel` / `GetAddEntityPrimaryImage` / `GetEntityMenuLabel` | getter | `RibbonStateService` catalogue projection |
| `GetColumnVisibilityAllLabel` / `GetColumnVisibilityLabel` / `GetColumnVisibilityImage` | getter | `RibbonStateService` + `GanttColumnVisibility` |
| `GetDescriptionLabel*` / `GetDateLabel*` / `GetCustomStyle*` | getter | `RibbonStateService` per-row projections |
| `GetPlotStartDate` / `GetPlotFinishDate` / `GetPlotStartAuto` / `GetPlotFinishAuto` | getter | snapshot |
| `GetPlotStartDateEnabled` / `GetPlotFinishDateEnabled` | getter | snapshot (`!auto`) |
| `GetTimeScale` | getter | snapshot (scale + label form) |
| `GetDurationModeLabel` / `GetDurationCalendarPressed` / `GetDurationWorkingPressed` | getter | `RibbonStateService.GetDurationMode` |
| `GetSize` / `GetMargin` / `GetMarginEnabled` / `GetMarginCm` / `GetMarginCmEnabled` / `GetSizeWidthCm` / `GetSizeWidthCmEnabled` / `GetPlotHeightLabel` | getter | snapshot |
| `GetToggleAutoRefreshLabel` / `GetToggleAutoRefreshPressed` | getter | snapshot |
| `GetToggleCellLockLabel` / `GetToggleCellLockImage` / `GetToggleCellLockPressed` | getter | protection state |
| `GetToggleChartLockLabel` / `GetToggleChartLockImage` / `GetToggleChartLockPressed` | getter | protection state |
| `GetExportPngLabel` / `GetExportPngClipboardPressed` / `GetExportPngFilePressed` | getter | snapshot |
| `GetCriticalIntervalEnabled` | getter | `IsEnabled(entCriticalInterval)` |

### 4.5 Ordering and visibility today

- Order: Get started → Data → Outline → Columns → Labels → Style → Chart → Size → Sheet → Export → Diagnostics.
- Top-level command-bearing controls (including the nine split primaries): **42** of the 73.
- Commands reachable only through a menu today: **31** menu children across nine menus (9 activity, 5 milestone, 3 element, 1 paste, 6 column, 3 duration, 1 refresh, 1 repair, 2 PNG target).
- Hidden groups in FirstRun: everything except Get started and Diagnostics. Hidden in NeedsRepair: Get started and Export.

### 4.6 Tests and gates that touch the ribbon

| Test / gate | What it pins | Must change in this plan? |
|---|---|---|
| `GanttRibbonXmlTests.Ribbon_declares_getEnabled_on_exactly_the_gated_controls` ([`:375`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:375)) | Every `getEnabled`-bearing button, toggle, drop-down, menu and edit box, **grouped by element type**, not by one document order | **No** — zero entries change; the full reason is in §9.1. Revision 1 wrongly said "Yes" |
| `GanttRibbonXmlTests.The_custom_style_selector_lives_in_the_style_group` ([`:96`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:96)) | Style group is a single vertical box; Chart title sits in Labels | **Yes** — the two groups merge |
| `GanttRibbonXmlTests.The_sheet_group_puts_the_fix_and_refresh_splits_beside_one_stacked_column` ([`:150`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:150)) | Sheet group children and stack order | **No** — Sheet is untouched |
| `GanttRibbonXmlTests.Get_started_holds_exactly_the_large_initialise_button` ([`:82`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:82)) | First-run group is one large button | **No** |
| `GanttRibbonXmlTests.Ribbon_ids_are_unique_across_the_whole_tab` ([`:559`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:559)) | Global id uniqueness | **No** — new ids are checked by it |
| `GanttRibbonXmlTests.Every_ribbon_group_declares_the_visible_callback` ([`:59`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:59)) | Every group carries `getVisible` | **No** — surviving groups keep it |
| `GanttRibbonXmlTests.Undo_paste_is_gated_by_its_session_getter` ([`:530`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:530)) | Undo's own getter | **No** — finds the button anywhere in the document |
| `GanttRibbonXmlTests.Plot_measure_row_is_the_width_box_and_the_height_label` ([`:588`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:588)) | Width box + height label | **No** |
| `GanttRibbonXmlTests.Callbacks.The_columns_control_is_a_split_button_whose_menu_rows_are_the_columns` ([`:20`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.Callbacks.cs:20)) | Split structure, child order, non-duplication of the old combo | **No** — queries by id, not by group |
| `GanttRibbonXmlTests.Callbacks.The_columns_split_button_carries_the_single_gate` ([`:133`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.Callbacks.cs:133)) | One gate on the split | **No** |
| `GanttRibbonXmlTests.Callbacks.The_duration_control_is_a_split_button_with_two_toggles_and_the_settings_row` ([`:78`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.Callbacks.cs:78)) | Duration split structure | **No** |
| `GanttRibbonXmlTests.Callbacks.The_three_entity_menus_partition_the_catalogue` ([`:457`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.Callbacks.cs:457)) | Three menus equal the catalogue | **No** — the menus are not merged |
| `GanttRibbonXmlTests.Callbacks.The_export_group_carries_the_actions_and_no_width_input` ([`:555`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.Callbacks.cs:555)) | No edit box/drop-down/label in Export | **No** |
| `GanttRibbonXmlTests.Callbacks.The_export_png_action_is_a_split_button_with_a_target_menu` ([`:578`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.Callbacks.cs:578)) | PNG split structure | **No** |
| `GanttRibbonXmlTests.Callbacks.Every_actionable_control_carries_a_unique_keytip_and_accessible_description` ([`:353`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.Callbacks.cs:353)) | Keytip presence/uniqueness, screentip, supertip | **No** — new split containers are outside the queried element set, and every moved control keeps its text |
| `GanttRibbonXmlTests.Callbacks.Ribbon_help_text_is_offline_only` ([`:499`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.Callbacks.cs:499)) | No URL in help text | **No** |
| `GanttRibbonChartTests.Chart_group_declares_start_finish_and_scale_rows` ([`:26`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:26)) | Exact label list in Chart | **Yes** — Size rows join the group |
| `GanttRibbonChartTests.Chart_group_declares_the_time_scale_dropdown` ([`:76`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:76)) | Exactly one drop-down in Chart | **Yes** — rewritten to "exactly one `ddnPlotTimeScale`" |
| `GanttRibbonChartTests.PlotSize_group_declares_dimensions_presets_and_margin` ([`:118`](../tests/GanttCreator.AddIn.Tests/GanttRibbonChartTests.cs:118)) | Literal `grpPlotSize` and its controls | **Yes** — re-anchored to `boxChartSize` inside the Chart group |
| `AddRowRibbonTests.Ribbon_declares_the_data_group_controls` ([`:20`](../tests/GanttCreator.AddIn.Tests/AddRowRibbonTests.cs:20)) | Data's direct split children are exactly four | **Yes** — Columns split joins Data |
| `CollapseGroupsRibbonTests.The_outline_group_sits_between_data_and_labels` ([`:53`](../tests/GanttCreator.AddIn.Tests/CollapseGroupsRibbonTests.cs:53)) | Data < Outline < Labels | **No** — still true |
| `RibbonCallbackSignatureTests` ([`:45`](../tests/GanttCreator.AddIn.Tests/RibbonCallbackSignatureTests.cs:45)) | Per-element callback arity | **No** |
| `RibbonStateSnapshotTests` visibility facts ([`:227`](../tests/GanttCreator.AddIn.Tests/RibbonStateSnapshotTests.cs:227)) | Modes hide/show Data, Outline, Export, Get started, Diagnostics | **No** |
| `check-ribbon-glyphs.ps1` | XML ↔ glyph catalogue agreement | **No** for moved controls; new split containers carry no `getImage` |
| `check-ribbon-icons.ps1` | No `imageMso` remains | **No** |

---

## 5. Proposed layout

### 5.1 Design rules applied

1. **Ordering principle — workflow order, frequency as the tie-break inside a group.** Left to right mirrors the order of the work: set up → author rows → structure them → format labels/style → configure the chart's dates, scale and page → maintain the sheet → deliver → support.
2. **A command lives at the level where it is used.** A command that is a variation of another command's action goes into that command's menu; a command used independently stays top-level.
3. **A merge is only allowed when the visibility predicates are identical.** Data, Outline, Columns, Labels, Style, Chart, Size and Sheet all share `Mode != FirstRun`, so merging among them changes no gating. Export (`Mode == Ready`), Get started (`Mode == FirstRun`) and Diagnostics (always) are never merged, because that *would* change visibility.
4. **Owner-ruled ordering inside a surviving group is not churned.** The Sheet stack, the Data entity menus, the Chart date rows and the Export order keep their internal order.
5. **No command id, callback, gate or keytip changes.** New ids are layout containers only.

### 5.2 Tab and group flow

```mermaid
flowchart LR
    subgraph before [Before: 11 groups]
        direction LR
        B1[Get started] --> B2[Data] --> B3[Outline] --> B4[Columns] --> B5[Labels] --> B6[Style] --> B7[Chart] --> B8[Size] --> B9[Sheet] --> B10[Export] --> B11[Diagnostics]
    end

    subgraph after [After: 8 groups]
        direction LR
        A1[Get started] --> A2[Data] --> A3[Outline] --> A4[Format] --> A5[Chart] --> A6[Sheet] --> A7[Export] --> A8[Diagnostics]
    end
```

### 5.3 Group-by-group before → after

#### Get started (`grpGetStarted`)

| Before | After | Change |
|---|---|---|
| `btnInitialiseSheet`, large, keytip `I` | same | none — already correct (single action, FirstRun only) |

#### Data (`grpData`) — rows and columns

| Before | After | Change |
|---|---|---|
| `spbAddActivity` + `mnuAddActivity` (9 activity/event/procurement items) | same | none |
| `spbAddMilestone` + `mnuAddMilestone` (5 items) | same | none |
| `spbAddElements` + `mnuAddElements` (3 items) | same | none |
| `spbPasteActivities` + `mnuPasteActivities` with `btnPasteWithPreview` | menu gains `sepPasteUndo` then `btnUndoPaste` | **move** — Undo paste becomes a menu row of the Paste split |
| `grpColumns` group: `spbColumnVisibility` + menu + 6 `col*` rows | becomes a direct child of `grpData`, **before** `btnRemove` | **group absorbed** (revision 2; review N5) |
| `btnRemove`, large | same, now after the Columns split | none |
| `btnUndoPaste`, normal, keytip `UP` | inside `mnuPasteActivities`, normal menu row | **move** |

Proposed XML shape (ids and callbacks unchanged):

```xml
<group id="grpData" label="Data" getVisible="GetVisible">
  <splitButton id="spbAddActivity" size="large" getEnabled="GetEnabled"> ... </splitButton>
  <splitButton id="spbAddMilestone" size="large" getEnabled="GetEnabled"> ... </splitButton>
  <splitButton id="spbAddElements" size="large" getEnabled="GetEnabled"> ... </splitButton>
  <splitButton id="spbPasteActivities" size="large" getEnabled="GetEnabled">
    <button id="btnPasteActivities" ... onAction="OnPasteActivitiesClick"/>
    <menu id="mnuPasteActivities">
      <button id="btnPasteWithPreview" ... onAction="OnPasteWithPreviewClick"/>
      <menuSeparator id="sepPasteUndo"/>
      <button id="btnUndoPaste" label="Undo paste" getImage="GetGlyph" keytip="UP"
              screentip="Undo the last pasted list"
              supertip="... Disabled unless the last pasted rows are still one unchanged block."
              getEnabled="GetUndoPasteEnabled" onAction="OnUndoPasteClick"/>
    </menu>
  </splitButton>
  <splitButton id="spbColumnVisibility" size="large" getEnabled="GetEnabled"> ... </splitButton>
  <button id="btnRemove" size="large" ... />
</group>
```

#### Outline (`grpOutline`)

| Before | After | Change |
|---|---|---|
| Three 2-wide rows: Promote/Demote, Up/Down, Expand all/Collapse all | identical | none — the grid is already the narrowest lossless shape |

#### Format (`grpLabels`, label changes to "Format")

| Before | After | Change |
|---|---|---|
| `grpLabels`: `btnChartTitle`, `boxDescriptionLabel`, `boxDateLabel` | `grpLabels` label "Format": `boxFormatColumn`, `boxDescriptionLabel`, `boxDateLabel` | **merge** |
| `grpStyleTheme`: `boxCustomStyle` (vertical: `btnThemeSettings`, `lblCustomStyle`, `ddnCustomStyle`) | `boxCustomStyle` (horizontal) inside `boxFormatColumn` | **merge + reflow** |
| `btnChartTitle` | inside `boxFormatColumn`, above `btnThemeSettings` | **move** |
| `lblCustomStyle` caption text "Custom style:" | unchanged | none |

`boxFormatColumn` (new layout container, `boxStyle="vertical"`) contains, in order: `btnChartTitle`, `btnThemeSettings`, `boxCustomStyle` (now horizontal with `lblCustomStyle` + `ddnCustomStyle`). The group therefore reads as two caption rows and one column of two buttons plus the style row — three rows total, no taller than today's Labels plus Style side by side.

**Constant naming (recorded, not churned):** `RibbonControlIds.LabelsGroup` keeps its name and now identifies the group labelled "Format". Renaming it is compile-time only and changes no behaviour, so it is deliberately left for a later mechanical pass; until then, a reader must know that `LabelsGroup` means Format.

#### Chart (`grpPlotArea`) — dates, scale, duration, page size

| Before | After | Change |
|---|---|---|
| `boxPlotStart`, `boxPlotFinish`, `boxPlotTimeScale`, `spbDurationMode` as siblings | `boxChartDates` (vertical) = `boxPlotStart` + `boxPlotFinish` + `boxPlotTimeScale`; `boxChartSize` (vertical) = `boxSizePreset` + `boxMargin` + `boxPlotDimensions`; `spbDurationMode` last | **merge Size + reflow** |
| `boxSizePreset`, `boxMargin`, `boxPlotDimensions` (from `grpPlotSize`) | inside `boxChartSize` | **move** |
| `lblSize`, `ddnSize`, `lblMargin`, `ddnMargin`, `edtMarginCm`, `lblMarginUnit`, `lblSizeWidth`, `edtSizeWidthCm`, `lblSizeWidthUnit`, `lblPlotHeight` | unchanged, now descendants of `grpPlotArea` | **group absorbed** |

Both new boxes are layout containers only; every control keeps its id, size, keytip, callback and gate. The group remains three rows tall.

#### Sheet (`grpSheet`)

| Before | After | Change |
|---|---|---|
| Refresh split, 4-row stack, Fix split | identical | none — owner-ruled order R5.18e, correct as is |

#### Export (`grpExport`)

| Before | After | Change |
|---|---|---|
| `btnCopyEditable` large | primary of new `spbCopySend`, large | **wrapped** |
| `btnSendToPowerPoint` large | `btnSendToPowerPoint` inside `mnuCopySend`, normal menu row | **move into menu** |
| `spbExportPng` + menu | identical | none |

```xml
<splitButton id="spbCopySend" size="large" getEnabled="GetEnabled">
  <button id="btnCopyEditable" label="Copy editable" getImage="GetGlyph" keytip="CP"
          screentip="Copy the Gantt as editable shapes" supertip="..." getEnabled="GetEnabled"
          onAction="OnCopyEditableClick"/>
  <menu id="mnuCopySend">
    <button id="btnSendToPowerPoint" label="Send to PowerPoint" getImage="GetGlyph" keytip="SP"
            screentip="Send the Gantt to PowerPoint" supertip="..." getEnabled="GetEnabled"
            onAction="OnSendToPowerPointClick"/>
  </menu>
</splitButton>
```

#### Diagnostics (`grpDiagnostics`) — unchanged in revision 2

| Before | After | Change |
|---|---|---|
| `btnDiagnostics` normal, keytip `D` | same | none |
| `btnOpenLog` normal, keytip `L` | same | none |

**Revision 1 proposed `spbDiagnostics`; revision 2 withdraws it.** The review's B2 is correct on the facts and on the risk: ADR-0058's recovery exemption ([`0058:48-50`](../docs/adr/0058-ribbon-tab-context-and-active-sheet-gating.md:48)) exists so a recovery action is never hidden behind the state it recovers from, and revision 1 put `btnOpenLog` under a primary gated on `HasActiveWorkbook` while the log item is gated on `LogAvailable`.

The union-gate alternative (`HasActiveWorkbook || LogAvailable`, the review's own suggestion) is **considered and rejected here**: it fixes the container's state but not the primary's. In the log-without-workbook state the container would be enabled while `btnDiagnostics` is disabled, so the log would still depend on the host opening a menu beside a disabled primary — the exact unknown (U3) the design must not depend on. Gating the container on the narrower `LogAvailable` instead would hide Diagnostics whenever the log is missing, which is worse.

**Chosen resolution: Open log keeps its own visible control.** No split, no container gate, no new id, no dependency on U3. This is the only option that is provably correct in every state, and it costs 72 px against revision 1's Diagnostics width (group width 156 instead of 84). The cost is carried in §7 and §10.2 R3.

##### Per-state visibility — no state loses a command it had before

| State | `btnDiagnostics` | `btnOpenLog` | Group visible | What the user sees |
|---|---|---|---|---|
| No workbook, no log file yet | disabled (`HasActiveWorkbook` false) | disabled (`LogAvailable` false) | yes (`IsVisible` always true) | Both buttons greyed; nothing was reachable before either |
| No workbook, log file exists | disabled | **enabled** | yes | **Open log is clickable** — the recovery surface works in exactly the state it exists for, as an ordinary top-level button |
| Workbook, log file exists | enabled | enabled | yes | Both clickable |
| Workbook, no log file yet | enabled | disabled | yes | Diagnostics clickable; Open log greyed |

No row of this table has a command that was reachable before and is not reachable after: every gate value and both ids are byte-identical to today, and neither command moved.

#### 5.3.1 Per-control deltas — size, keytip, screentip, supertip

Every control not named below keeps its current `size`, `keytip`, `screentip` and `supertip` byte for byte. The complete per-control values are in §4.3 and §4.3.1.

| id | size before → after | keytip | screentip | supertip |
|---|---|---|---|---|
| `btnUndoPaste` | `normal` top-level → normal menu row (no `size` attribute; menu rows are fixed-size) | `UP` unchanged | unchanged | gains "Disabled unless the last pasted rows are still one unchanged block." |
| `btnSendToPowerPoint` | `size="large"` → menu row (no `size` attribute) | `SP` unchanged | unchanged | gains "Disabled until the workbook is fully initialised and its own sheet is active." |
| `btnCopyEditable` | `large` → primary of a `large` splitButton (renders identically) | `CP` unchanged | unchanged | unchanged |
| `btnOpenLog` | `normal` unchanged — revision 2 keeps it top-level | `L` unchanged | unchanged | unchanged |
| `btnDiagnostics` | `normal` unchanged — revision 2 keeps it top-level | `D` unchanged | unchanged | unchanged |
| `btnAddActivity`, `btnAddMilestone`, `btnAddDelineator` | `large` split primaries unchanged | unchanged | unchanged | gain the "no initialised table / another sheet active" clause |
| `btnRemove` | `large` unchanged | `X` unchanged | unchanged | gains the "active cell not in a body row" clause |
| `btnPromoteToParent`, `btnDemoteToChild`, `btnMoveUp`, `btnMoveDown` | `normal` unchanged | unchanged | unchanged | gain "Disabled when the selected row cannot move that way." |
| `btnExpandAllGroups`, `btnCollapseAllGroups` | `normal` unchanged | unchanged | unchanged | gain the "no outline groups" clause |
| `ddnDescriptionLabel`, `ddnDateLabel`, `ddnCustomStyle` | `normal` unchanged (drop-downs cannot take `size`) | unchanged | unchanged | gain the single-row / custom-style clauses |
| `entCriticalInterval` | menu row unchanged | `CRI` unchanged | unchanged | gains the "no row can own an interval" clause |
| All Size, Chart, Format and Columns controls | unchanged, including their `size` where present | unchanged | unchanged | unchanged unless listed above |

`size` is not added to any `dropDown`, `checkBox` or `editBox`. The EditBox class page confirms `editBox` has no `size` ([§3.8](#38-guidance-provenance-revision-2)); `dropDown` size is unverified and unused (U1); no `comboBox` exists.

#### 5.3.2 Nested `box` — legality and the one-edit fallback

The design keeps three nested-box structures, all now backed by Microsoft's CT_Box definition ([§2.1 F26](#21-facts-verified-in-this-repository-unless-a-url-is-given), [§3.8](#38-guidance-provenance-revision-2)):

| Container | `boxStyle` | Children | Nesting |
|---|---|---|---|
| `boxFormatColumn` | vertical | `btnChartTitle`, `btnThemeSettings`, `boxCustomStyle` | `boxCustomStyle` is a horizontal box inside a vertical box |
| `boxChartDates` | vertical | `boxPlotStart`, `boxPlotFinish`, `boxPlotTimeScale` | three horizontal boxes inside a vertical box |
| `boxChartSize` | vertical | `boxSizePreset`, `boxMargin`, `boxPlotDimensions` | three horizontal boxes inside a vertical box |

`boxCustomStyle` survives with the same id and becomes horizontal, so the nested shape is "vertical box containing a horizontal box" — the same construct as the Chart columns.

**The page that proves it:** Microsoft Learn, "Box Class" (DocumentFormat.OpenXml.Office2010.CustomUI), §2.3.23 CT_Box. Its child list contains `box: A CT_Box element, as specified in section 2.3.23`; its "Referenced by" line names `CT_Box` as well as `CT_Group`; its schema fragment is `<xsd:group ref="EG_Controls" minOccurs="0" maxOccurs="1000"/>`. A box is therefore a legal child of a box in the same 2009/07 namespace this document uses.

**The fallback, if the live host refuses the load or renders the nesting badly.** One edit per container, done in one commit, restoring exactly the shipped flat form:

1. In `boxFormatColumn`, delete the wrapper element and promote its three children to direct children of `grpLabels`, leaving `boxCustomStyle` as a **vertical** box again with `btnThemeSettings`, `lblCustomStyle`, `ddnCustomStyle`. (This is the current `grpStyleTheme` shape, re-homed.)
2. In `grpPlotArea`, delete `boxChartDates` and `boxChartSize` wrappers and promote `boxPlotStart`, `boxPlotFinish`, `boxPlotTimeScale`, `boxSizePreset`, `boxMargin`, `boxPlotDimensions` to direct children of the group, in that order, with `spbDurationMode` last.

After that edit the document is structurally identical to revision 1's *flattened* alternative: no nested box anywhere, every id and callback unchanged. Its width cost is in §7.4 (Chart 1 234, Format 616, total 3 336, −5.3%). The implementer must record which form loaded in the Office gate; the fallback is a product decision only if the primary form fails to load, not a preference.

### 5.4 Proposed split buttons

| Split | Primary (existing id) | Menu children (existing ids) | Why the primary is unambiguous |
|---|---|---|---|
| `spbCopySend` (new container) | `btnCopyEditable` | `btnSendToPowerPoint` | Copy is the general delivery and the pipeline both use; Send is one specific destination. Copy works without PowerPoint, so it is the safe default. Both children share `READY+G`, so the container and primary disable together |
| `spbPasteActivities` (extended) | `btnPasteActivities` | `btnPasteWithPreview`, `sepPasteUndo`, `btnUndoPaste` | Paste is the action; forced preview is a variant of that action. **Undo is the inverse, not a variation** — its demotion is a human decision (D3) with its cost stated in §5.4.1 and §10.1 |
| `spbAddActivity`, `spbAddMilestone`, `spbAddElements` | existing | existing | unchanged — already unambiguous family primaries that follow the last pick (R5.18g) |
| `spbColumnVisibility` | `btnColumnVisibilityAll` | six `col*` rows | unchanged — one obvious "all" action plus per-column variants (ADR-0065 D3) |
| `spbDurationMode` | `btnDurationMode` | two toggles + work-day settings | unchanged — the primary names and toggles the current mode |
| `spbRefresh` | `btnRefreshSheet` | `btnToggleAutoRefresh` | unchanged — the switch sits inside the action it governs (R5.20) |
| `spbFix` | `btnRepairConfig` | `btnValidateSheet` | unchanged — repair is the remedy, validate is the diagnostic companion |
| `spbExportPng` | `btnExportPng` | two target toggles | unchanged — one action, target chosen in the menu |

#### 5.4.1 Discoverability of the two demotions (revision 2)

Revision 1 demoted three commands; revision 2 demotes two and restores Open log. Each remaining demotion gets its cost stated in one sentence and its mitigation named.

| Demoted command | Discoverability cost, in one sentence | Why it is still an improvement | Mitigation in this plan |
|---|---|---|---|
| `btnUndoPaste` | `GetUndoPasteEnabled` is the only visible signal that the last paste is still undoable, and inside a closed menu that signal is invisible until the user opens the Paste arrow. | It removes a permanently visible 64 px control whose only purpose is to reverse an action that just happened; it now sits in the menu of the control that produced the paste, separated by `sepPasteUndo`, and it is **at most one extra click** from the Data group: before, one click on a top-level button in Data; after, one click on the Paste arrow that is already in Data, then the Undo row. No navigation away from Data is introduced. | The row keeps its `UP` keytip and gains a supertip stating exactly when it is disabled (§5.6). The state is still visible the moment the menu opens |
| `btnSendToPowerPoint` | Once the Copy arrow is closed, nothing on the ribbon says "Send to PowerPoint" — the only visible label is "Copy editable", which names a different command. | Copy and Send run the identical export pipeline; Copy is the destination that works without PowerPoint and therefore the safe default, and folding Send under it saves 150 px against two large buttons. | `btnCopyEditable`'s supertip gains "Open the list to send the same group to PowerPoint." (§5.6) so the closed-arrow state still names the hidden command |

Open log is **not** in this table because revision 2 restores it to its top-level button; it has no discoverability cost and no gating dependency.

### 5.5 Rejected split buttons (and why)

| Rejected | Reason |
|---|---|
| One `Add` split over all 17 entity types | It would delete `btnAddMilestone` and `btnAddDelineator`, their callbacks and the per-family remembered pick (R5.18g) — a command removal, not a layout change |
| A split whose primary is `btnRemove` | A destructive command must not be one click under a benign shared label; the UX guidance says keep destructive commands away from frequent neighbours |
| A split pairing `btnWarnings` with refresh | Warnings are a read-only view of a past render, not a refresh variant; the stack order is an owner ruling (R5.18e) |
| A split over the two lock toggles | A split has one primary; two independent pressed states cannot be expressed, and each toggle's label carries its own state |
| A split around `btnInitialiseSheet` | Single-command first-run surface; the UX guidance says do not collapse a one-button group |
| **A split around Diagnostics (revision 1's `spbDiagnostics`)** | **Rejected on ADR-0058.** Its two commands have different gates (`W` and `LogAvailable`), so neither can be the primary of a container that is correct in every state; a union-gated container would still need a menu to open beside a disabled primary. Open log stays top-level |
| A split of `btnThemeSettings` + `btnChartTitle` | Different object classes (theme vs title); no obvious primary without privileging one arbitrarily |
| A split of `ddnSize`/`ddnMargin` | Drop-downs cannot be menu children, and a split primary must be a button |

### 5.6 Accessibility, labels and discoverability

- **KeyTips**: already complete and pinned — all 73 command-bearing controls carry a 1–3 character keytip, unique case-insensitively. The reshape changes none. The one new split container (`spbCopySend`) carries no keytip, matching every existing splitButton; the primaries keep their own (`CP`, `PA`, `UP`), and `btnDiagnostics` (`D`) and `btnOpenLog` (`L`) keep theirs because neither moves.
- **ScreenTips**: unchanged.
- **SuperTips**: add a "Disabled when …" clause to the gated controls, so a grey control explains itself. Proposed additions (text only, no structural change):

| Control | Added clause |
|---|---|
| `btnAddActivity` / `btnAddMilestone` / `btnAddDelineator` | "Disabled when the workbook has no initialised Gantt table or another sheet is active." |
| `btnRemove` | "Disabled when the active cell is not in a table body row." |
| `btnPromoteToParent` / `btnDemoteToChild` / `btnMoveUp` / `btnMoveDown` | "Disabled when the selected row cannot move that way." |
| `btnExpandAllGroups` / `btnCollapseAllGroups` | "Disabled when the table has no outline groups." |
| `ddnDescriptionLabel` / `ddnDateLabel` | "Disabled unless exactly one table row is selected." |
| `ddnCustomStyle` | "Disabled unless one Custom Activity or Custom Milestone row is selected and a custom style exists." |
| `entCriticalInterval` | already states the parent rule; add "Disabled when no row can own an interval." |
| `btnUndoPaste` | add "Disabled unless the last pasted rows are still one unchanged block." |
| `edtPlotStartDate` / `edtPlotFinishDate` and their calendar buttons | already states "disabled while automatic"; no change |
| `ddnMargin` | already states "disabled while the size is Custom"; no change |
| Export commands | "Disabled until the workbook is fully initialised and its own sheet is active." |
| `btnCopyEditable` | add "Open the list to send the same group to PowerPoint." — the closed arrow must still name the command it hides |

- **Label casing**: the tab is already sentence case for action labels ("Refresh chart", "Copy editable", "Send to PowerPoint", "Duplicate chart") and uses "..." consistently for dialogs. **No label churn is proposed** — changing labels would widen or narrow groups and invalidate screenshots for no functional gain. The only label change is the group caption "Labels" → **"Format"**, which is a group label, not a control label.

### 5.7 Where the current layout is already correct (not churned)

- Sheet's internal order and the 4-row stack (R5.18e, owner ruling 2026-11-13).
- Export's internal order (Copy, Send, PNG) — preserved, with Send one level down.
- Diagnostics last on the tab.
- Data's three entity menus and their catalogue partition.
- Outline's 2×3 grid.
- The Chart date rows' internal order (label, box, calendar, Auto).
- The Size rows' internal order (Size, Margin, Width + height readout).

---

## 6. Retention proof

### 6.1 Command-bearing id set (the set that must not change)

The compared set is every `button`, `toggleButton`, `dropDown`, `editBox` and `checkBox` id, including menu items and split primaries. **73 ids before, the same 73 after, set difference empty.**

Before (grouped for readability): `btnInitialiseSheet`; `btnAddActivity`, `entAsPlannedActivity`, `entAsBuiltActivity`, `entBaselineActivity`, `entCustomActivity`, `entDelayEvent`, `entCriticalInterval`, `entAsPlannedProcurement`, `entAsBuiltProcurement`, `entBaselineProcurement`; `btnAddMilestone`, `entAsPlannedMilestone`, `entAsBuiltMilestone`, `entBaselineMilestone`, `entCriticalMilestone`, `entCustomMilestone`; `btnAddDelineator`, `entDelineator`, `entSpacer`, `entSplitter`; `btnPasteActivities`, `btnPasteWithPreview`; `btnRemove`, `btnUndoPaste`; `btnPromoteToParent`, `btnDemoteToChild`, `btnMoveUp`, `btnMoveDown`, `btnExpandAllGroups`, `btnCollapseAllGroups`; `btnColumnVisibilityAll`, `colType`, `colActivityID`, `colDescription`, `colStart`, `colFinish`, `colDuration`; `btnChartTitle`, `ddnDescriptionLabel`, `ddnDateLabel`; `btnThemeSettings`, `ddnCustomStyle`; `edtPlotStartDate`, `btnPlotStartCalendar`, `chkPlotStartAuto`, `edtPlotFinishDate`, `btnPlotFinishCalendar`, `chkPlotFinishAuto`, `ddnPlotTimeScale`, `btnDurationMode`, `btnDurationCalendar`, `btnDurationWorking`, `btnWorkDaySettings`; `ddnSize`, `ddnMargin`, `edtMarginCm`, `edtSizeWidthCm`; `btnRefreshSheet`, `btnToggleAutoRefresh`, `btnWarnings`, `btnToggleCellLock`, `btnToggleChartLock`, `btnDuplicateChart`, `btnRepairConfig`, `btnValidateSheet`; `btnCopyEditable`, `btnSendToPowerPoint`, `btnExportPng`, `btnExportPngTargetClipboard`, `btnExportPngTargetFile`; `btnDiagnostics`, `btnOpenLog`.

After: identical. **Two** of them (`btnUndoPaste`, `btnSendToPowerPoint`) are now menu rows rather than top-level controls; their ids, callbacks, gates and keytips are unchanged. `btnOpenLog` does not move.

### 6.2 Layout-container id changes (not commands)

| Added | Removed | Why |
|---|---|---|
| `spbCopySend` (splitButton) | — | New container around Copy editable and Send to PowerPoint |
| `mnuCopySend` (menu) | — | Its menu |
| `sepPasteUndo` (menuSeparator) | — | Separator before Undo paste |
| `boxFormatColumn` (box) | — | Format column |
| `boxChartDates`, `boxChartSize` (boxes) | — | Chart reflow |
| — | `grpColumns` (group) | Its child moved into Data |
| — | `grpStyleTheme` (group) | Its children moved into Format |
| — | `grpPlotSize` (group) | Its children moved into Chart |

No other id is added, removed or renamed. The 46 distinct `onAction` names and the 4 distinct `onChange` names are unchanged; no C# callback is renamed or deleted. Revision 2 adds no `spbDiagnostics` or `mnuDiagnostics`.

### 6.3 Reachability of every control that appears to change

| Control | Before | After | Still reachable how |
|---|---|---|---|
| `btnUndoPaste` | Data group, top-level | Paste split menu | Open the Paste split's arrow; one extra click. The Paste split is the **fifth** control of Data, and the arrow is its own 12 px hit target |
| `btnSendToPowerPoint` | Export group, top-level large | Copy split menu | Open the Copy split's arrow; one extra click |
| `btnColumnVisibilityAll` + 6 column rows | Columns group | Data group, directly **before** `btnRemove` | Same split, same menu, same one click; deliberately not after the destructive control |
| `btnChartTitle` | Labels group | Format group | Same button |
| `ddnCustomStyle` | Style group | Format group | Same drop-down |
| All Size controls | Size group | Chart group, second column | Same controls, same rows |
| `btnCopyEditable` | large button | large split primary | Same click target |
| `btnDiagnostics`, `btnOpenLog` | Diagnostics group, top-level | **unchanged** | Same buttons, same gates, same position |

### 6.4 Gating-preservation matrix (revision 2)

`getVisible` and `getEnabled` are separate columns. A group's `getVisible` decides whether the container is on the tab at all; a control's `getEnabled` decides whether it can be clicked. The last column must be **empty for every row**; a non-empty cell is a blocking regression.

| Control id | `getVisible` (group) before → after | `getEnabled` before → after | Container gate (`getEnabled`) | Reachable in these states | State reachable before, not after |
|---|---|---|---|---|---|
| `btnUndoPaste` | Data `Mode != FirstRun` → Data `Mode != FirstRun` | `GetUndoPasteEnabled` → same | `spbPasteActivities` = `W+S+G` | Data visible, split enabled, a paste session is armed for the active chart | **none** — arming is chart-keyed and only exists after a successful paste on an initialised Gantt sheet, which is a subset of `W+S+G` |
| `btnSendToPowerPoint` | Export `Mode == Ready` → Export `Mode == Ready` | `READY+G` → same | `spbCopySend` = `READY+G` | Export visible and active sheet is the Gantt sheet | **none** — identical predicates |
| `btnCopyEditable` | Export `Mode == Ready` → Export `Mode == Ready` | `READY+G` → same | `spbCopySend` = `READY+G` | as above | **none** — it is the container's primary |
| `spbCopySend` (new container) | n/a — controls have no `getVisible` | `READY+G` (new arm) | — | Export visible and active sheet is the Gantt sheet | **none** — the container is enabled exactly when both its children are enabled |
| `spbColumnVisibility` + `btnColumnVisibilityAll` + 6 `col*` | Columns `Mode != FirstRun` → Data `Mode != FirstRun` | split `W+S+G` → same; primary and rows inherit | `spbColumnVisibility` itself | Workbook, initialised, Gantt sheet active — never selection (ADR-0065 D3) | **none** — the group predicate is identical on Data |
| `btnChartTitle` | Labels `Mode != FirstRun` → Format `Mode != FirstRun` | `W+S+G` → same | none (direct child of `boxFormatColumn`) | Workbook, initialised, Gantt sheet active | **none** |
| `btnThemeSettings` | Style `Mode != FirstRun` → Format `Mode != FirstRun` | `W+S+G` → same | none (inside `boxCustomStyle`) | as above | **none** |
| `ddnCustomStyle` | Style `Mode != FirstRun` → Format `Mode != FirstRun` | `W+S+G` + style-key row + ≥1 custom key → same | none (inside `boxCustomStyle`) | as above plus the style selection | **none** |
| `lblCustomStyle` | Style `Mode != FirstRun` → Format `Mode != FirstRun` | none (label) | none | wherever the row is visible | **none** |
| `ddnSize` | Size `Mode != FirstRun` → Chart `Mode != FirstRun` | `W+S+G` → same | none | Workbook, initialised, Gantt sheet active | **none** |
| `ddnMargin` | Size → Chart, same predicate | `GetMarginEnabled` → same | none | as above and size is not Custom | **none** |
| `edtMarginCm` | Size → Chart, same predicate | `GetMarginCmEnabled` → same | none | as above and margin is Custom | **none** |
| `edtSizeWidthCm` | Size → Chart, same predicate | `GetSizeWidthCmEnabled` → same | none | as above and size is Custom | **none** |
| Size labels (`lblSize`, `lblMargin`, `lblMarginUnit`, `lblSizeWidth`, `lblSizeWidthUnit`, `lblPlotHeight`) | Size → Chart, same predicate | none (labels) | none | wherever the row is visible | **none** |
| `btnDiagnostics` | Diagnostics always → always | `W` → same | none | any mode; enabled with a workbook | **none** — it does not move |
| `btnOpenLog` | Diagnostics always → always | `LogAvailable` → same | none | any mode; enabled when the log file exists | **none** — it does not move |

Standard applied to every row: the two merged groups (Labels/Style, Chart/Size) share the identical `Mode != FirstRun` arm at [`RibbonState.cs:435-442`](../src/GanttCreator.AddIn/RibbonState.cs:435), and Columns already shares it. No `getEnabled` attribute value changes anywhere in the document; §9.3 test 4 pins that as a map, including the split containers.

Evidence for the Undo row specifically, because it is the one row whose "none" depends on a cross-fact: `GetUndoPasteEnabled` is `PasteUndoSession.Current.IsAvailableFor(ActiveChart())` ([`GanttRibbon.Callbacks.cs:38`](../src/GanttCreator.AddIn/GanttRibbon.Callbacks.cs:38), [`RibbonStateService.State.cs:865`](../src/GanttCreator.AddIn/RibbonStateService.State.cs:865)), and `FindActiveChart` resolves the chart by the **active sheet name** ([`ExcelGanttChartLocator.cs:39`](../src/GanttCreator.Office/ExcelGanttChartLocator.cs:39)). A non-chart sheet resolves to null, so an enabled Undo implies the chart sheet is active; an armed paste also implies an initialised table. Enabled Undo is therefore a subset of `W+S+G`, which is exactly the Paste split's gate. The Office check in §9.5 measures the navigation edge rather than assuming it.

---

## 7. Width and complexity comparison

### 7.1 Model and assumptions

No Microsoft page publishes a per-control pixel width for Office RibbonX, so this is an **estimate** (see U4). Assumptions, at 96 dpi, derived from the documented 32/16 px image sizes plus a label allowance:

| Symbol | Control shape | Width used |
|---|---|---|
| L | large button / splitButton | 72 px (80 for the long "As-Planned Activity" primary) |
| S | small button | 64 px |
| DL | captioned drop-down row (labelControl + dropDown) | 168 px |
| E | edit box | 80 px |
| C | check box | 56 px |
| I | icon-only button | 24 px |
| G | group chrome | 12 px |

Rule: a group's width is the sum of its direct children's widths; a **horizontal** box's width is the sum of its children; a **vertical** box's width is its **widest** child. (Revision 1 stated the sum rule for both directions, contradicting its own Style and Sheet rows; the numbers were always computed with the widest-child rule, so only the sentence is corrected.)

Two corrections carried from the review: `btnRemove` is `size="large"` ([`Ribbon.xml:80`](../src/GanttCreator.AddIn/RibbonResources/Ribbon.xml:80)) and is modelled at 72 px, not 64; and `Diagnostics` is 156 px because revision 2 does not split it.

### 7.2 Before

| # | Group | Arithmetic | Width |
|---|---|---|---|
| 1 | Data | 80 + 72 + 72 + 72 + 72 + 64 + 12 | 444 |
| 2 | Outline | 3 boxes × (64 + 64) + 12 | 396 |
| 3 | Columns | 72 + 12 | 84 |
| 4 | Labels | 64 + 168 + 140 + 12 | 384 |
| 5 | Style | 168 + 12 | 180 |
| 6 | Chart | 200 + 200 + 160 + 72 + 12 | 644 |
| 7 | Size | 160 + 240 + 190 + 12 | 602 |
| 8 | Sheet | 72 + 100 + 64 + 12 | 248 |
| 9 | Export | 150 + 150 + 72 + 12 | 384 |
| 10 | Diagnostics | 64 + 80 + 12 | 156 |
| 11 | Get started | hidden at Ready | 0 |
| | **Total** | | **3 522** |

Data's six children are Add activity (80), Add milestone (72), Add elements (72), Paste (72), Remove (72, large), Undo paste (64) plus chrome.

### 7.3 After

| # | Group | Arithmetic | Width |
|---|---|---|---|
| 1 | Data | 80 + 72 + 72 + 72 + 72 + 72 + 12 | 452 |
| 2 | Outline | unchanged | 396 |
| 3 | Format | 168 + 168 + 140 + 12 | 488 |
| 4 | Chart | 200 + 240 + 72 + 12 | 524 |
| 5 | Sheet | unchanged | 248 |
| 6 | Export | 150 + 72 + 12 | 234 |
| 7 | Diagnostics | 64 + 80 + 12 | 156 |
| 8 | Get started | hidden at Ready | 0 |
| | **Total** | | **2 498** |

Data's children are Add activity (80), Add milestone (72), Add elements (72), Paste (72), Columns split (72), Remove (72) plus chrome; Undo paste has moved into the Paste menu, which adds no horizontal width. Format is `boxFormatColumn` (168: widest of the two 64 px buttons and the 168 px style row), `boxDescriptionLabel` (168), `boxDateLabel` (140) plus chrome. Chart is `boxChartDates` (200), `boxChartSize` (240), Duration split (72) plus chrome, proving the nested-boxes-retained design.

### 7.4 Comparison

| Measure | Before | After | Change |
|---|---|---|---|
| Groups | 11 | 8 | −3 (−27%) |
| Estimated width | 3 522 px | 2 498 px | −1 024 px (−29.1%) |
| Top-level command-bearing controls | 42 | 40 | −2 |
| Command-bearing controls | 73 | 73 | 0 |
| Split buttons | 9 | 10 | +1 |
| Menus | 9 | 10 | +1 |
| Menus with more than one item | 6 | 7 | +1 |
| Commands reachable only via a menu | 31 | 33 | +2 |

Sensitivity: if the host renders sibling boxes as columns of a single row rather than as stacked rows, the absolute numbers roughly halve but the **ratio** is stable (the same controls are removed from the horizontal flow). If the model is uniformly 25% high, the after total is **~1 874 px** and fits 1920×1080 at 100%; if it is accurate, the after total still exceeds 1920 and about one group collapses. **The ratio is the claim; the absolute fit is a measurement (§9.5), never a claim of this plan.**

**Fallback arithmetic (only if §5.3.2 is invoked).** Flattening the three nested boxes costs the Chart merge its second column and widens Format: Chart becomes 200 + 200 + 160 + 160 + 240 + 190 + 72 + 12 = **1 234**, Format becomes 64 + 64 + 168 + 168 + 140 + 12 = **616**, and the after total becomes **3 336**, a **−5.3%** change. That is close to D1 option (b) and would reopen D1. It is a contingency, not the design.

Against Microsoft's recommended limits, the eight groups divide into **six work groups** (Data, Outline, Format, Chart, Sheet, Export) plus the two groups whose visibility predicates forbid merging: Get started (`Mode == FirstRun`) and Diagnostics (visible in every mode). **Eight groups are visible at once in `Ready`, which exceeds the recommended six by two, deliberately**, because ADR-0056's mode rules forbid merging the other two. Revision 1 described this as meeting the recommendation; it does not, and the deliberate excess is the stronger claim.

---

## 8. Implementation steps

Each step is independently buildable and testable. **Standing invariant after every step:** the RibbonX document parses; every `id` attribute in the document (including the 13 `item` ids) is unique; no element carries `idQ` or `idMso`; every `onAction` and `onChange` name resolves to a `public` method on `GanttRibbon`; and §9.3's retention sets still equal their baseline. A step that cannot satisfy this invariant is not committed on its own; it is folded into the previous step or split differently.

| Step | Change | Expected state after this step | Gate runnable at this point |
|---|---|---|---|
| 0 | Raise [`docs/work-items/R5.27-ribbon-layout-reshape.md`](../docs/work-items/R5.27-ribbon-layout-reshape.md) with D1–D5 as gate decisions; note that this plan and its review are the design record. | The work item exists, links to the plan and review, and no code has changed. | `pwsh -NoProfile -File scripts/check-md-links.ps1` |
| 1 | Add `RibbonLayoutContractTests`: pin the 73 command ids, 46 `onAction` names, 4 `onChange` names, the 11 group ids, the id→parent map, and the gate map for all 73 commands **and 9 split containers**. | New tests pass against the **unchanged** XML. Reverting any pin is proven by the positive controls (§9.3). | `dotnet test tests/GanttCreator.AddIn.Tests --filter FullyQualifiedName~RibbonLayoutContractTests`; `pwsh -NoProfile -File scripts/verify-quick.ps1` |
| 2 | Add `sepPasteUndo`; move `btnUndoPaste` into `mnuPasteActivities` with its existing attributes. | 73 command ids and 46/4 callback sets unchanged; the ordered gated pin unchanged (Undo is excluded from it); `Undo_paste_is_gated_by_its_session_getter` still finds the button. | AddIn tests; `verify-quick.ps1` |
| 3 | Wrap `btnCopyEditable` + `btnSendToPowerPoint` in `spbCopySend`/`mnuCopySend`; add both to `RibbonControlIds`; add `spbCopySend` to `RibbonState.IsEnabled` on the existing `READY+G` arm. | 73 command ids unchanged; the gate map gains `spbCopySend = READY+G`; the ordered gated pin unchanged; the Export group's existing tests still pass. | AddIn tests; `verify-quick.ps1`; `verify-office.ps1` may confirm a disabled container closes the arrow |
| 4 | Move `spbColumnVisibility` (with `mnuColumnVisibility` and its six rows) into `grpData` **before** `btnRemove`; delete `grpColumns` from the XML, `RibbonControlIds` and the `RibbonState.IsVisible` arm. | 10 groups; `AddRowRibbonTests` updated to five splits with the Columns split last among splits; the gate map unchanged for `spbColumnVisibility`; the ordered gated pin unchanged. | AddIn tests; `verify-quick.ps1` |
| 5 | Merge `grpStyleTheme` into `grpLabels` as `boxFormatColumn` (vertical), with `boxCustomStyle` now horizontal; relabel the group "Format"; delete `grpStyleTheme` from the XML, `RibbonControlIds` and `IsVisible`. | 9 groups; the first nested box ships; the gate map unchanged (`btnChartTitle` still precedes `btnThemeSettings` among buttons; `ddnCustomStyle` still follows `ddnDateLabel` among drop-downs). | AddIn tests (rewritten format test); `verify-quick.ps1`. A live load check here is advisable because it is the first commit with nesting |
| 6 | Merge `grpPlotSize` into `grpPlotArea`: `boxChartDates` wraps the three date/scale rows, `boxChartSize` wraps the three Size rows, `spbDurationMode` last; delete `grpPlotSize` from the XML, `RibbonControlIds` and `IsVisible`. | 8 groups; the structural form is complete; the gate map unchanged (`ddnPlotTimeScale`, `ddnSize`, `ddnMargin` keep their type-group order; the edit boxes keep theirs); the three chart tests pass in their rewritten form. | AddIn tests; `verify-quick.ps1`; **`verify-office.ps1` required after this step** — it is the first point the full structure loads together |
| 7 | SuperTip "disabled when" pass over the gated controls (text only). | No structural change; the offline help-text test stays green; no URL is introduced. | AddIn tests; `verify-quick.ps1` |
| 8 | Update `docs/REPO-MAP.md`'s AddIn row, `docs/02-ARCHITECTURE.md`'s ribbon prose, `docs/03-ROADMAP.md` (add the R5.27 row) and `docs/STATUS.md`; record the Office evidence in the work item. | Docs describe the eight-group surface; the status file names R5.27; the work item carries the measured evidence, not a claim. | `check-md-links.ps1`, `check-status.ps1`, `check-cline-skills.ps1`, `verify-quick.ps1` |
| 9 | Branch-final gates. | Clean tree; every gate observed green, or reported `Not run` with a reason. | `pwsh -NoProfile -File scripts/verify.ps1` on a clean tree after the last commit; `pwsh -NoProfile -File scripts/verify-office.ps1` for the host behaviours in §9.5 |

Ordering rationale: step 1 is the contract that protects every later step; steps 2–3 are additive and reversible; steps 4–6 are the only structural merges and are isolated one group per commit; step 5 is the first nested-box commit, so a live load check is advised there even though step 6 is the mandatory Office gate; steps 7–8 are text and documentation. **No step edits the ordered gated-control pin**, because §9.1 proves it cannot change.

---

## 9. Test and gate plan

### 9.1 Existing tests: exactly what changes, and what must not

**Revision 1 told the implementer to reorder `Ribbon_declares_getEnabled_on_exactly_the_gated_controls`. That instruction is withdrawn.** The review is right: the pin groups by element type, it is not a single document order, and its expected list changes by **zero** entries.

#### 9.1.1 The ordered gate pin does not change

The pin builds its list by concatenating element types ([`GanttRibbonXmlTests.cs:408-417`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:408)):

```csharp
var gatedIds = doc.Descendants(ns + "button")
    .Concat(doc.Descendants(ns + "toggleButton"))
    .Concat(doc.Descendants(ns + "dropDown"))
    .Concat(doc.Descendants(ns + "menu"))
    .Concat(doc.Descendants(ns + "editBox"))
    .Where(button => button.Attribute("getEnabled") is not null
        && button.Attribute("getEnabled")?.Value
            is not ("GetPlotDimensionsEnabled" or "GetUndoPasteEnabled"))
```

The test says so itself: "the query groups by element type rather than by document order" ([`:510-512`](../tests/GanttCreator.AddIn.Tests/GanttRibbonXmlTests.cs:510)). Apply each move to that query:

| Move in this plan | Effect on the pin | Why |
|---|---|---|
| Columns group → Data | **none** | The only gated control in Columns is `spbColumnVisibility`, a `splitButton`. The query does not select `splitButton`. The six `col*` rows carry no `getEnabled` |
| Size group → Chart | **none** | `ddnSize` and `ddnMargin` are already the 5th and 6th drop-downs before and after; `boxChartDates` precedes `boxChartSize`, so `ddnPlotTimeScale` stays 4th. The edit boxes keep `PlotStartDate`, `PlotFinishDate`, `MarginCm`, `SizeWidthCm` in that order |
| Style group → Format | **none** | `btnChartTitle` already precedes `btnThemeSettings` among buttons; `ddnCustomStyle` already follows `ddnDateLabel` among drop-downs |
| Undo paste → Paste menu | **none** | Filtered out of the query by `GetUndoPasteEnabled` |
| Send to PowerPoint → Copy menu | **none** | Both are buttons and `btnCopyEditable` still precedes `btnSendToPowerPoint` inside `spbCopySend` |
| Copy / Send wrapped in `spbCopySend` | **none** | `splitButton` is not selected; wrapping changes parents, not element-type order |
| Diagnostics unchanged | **none** | No move |

Instruction to the implementer: **do not edit this test.** If it fails after a step, the XML move is wrong or the plan's analysis is wrong; report it rather than rewriting the pin. If a split container's own gate deserves a pin, §9.3 test 4 adds one over `splitButton`; it does not modify this assertion.

#### 9.1.2 Tests that genuinely must change (five)

Each entry quotes the assertion that moves, states the new assertion, and states why it is equivalent-or-stronger. None is deleted; none is loosened.

**(a) `The_custom_style_selector_lives_in_the_style_group` → `The_format_group_holds_title_theme_and_custom_style`**

Current assertions that must move:

```csharp
XElement customStyle = Assert.Single(style.Elements());
Assert.Equal("boxCustomStyle", (string?)customStyle.Attribute("id"));
Assert.Equal("vertical", (string?)customStyle.Attribute("boxStyle"));
Assert.Equal(new string?[] { ThemeSettings, "lblCustomStyle", CustomStyle }, boxChildren);
Assert.Equal("Custom style:", (string?)caption.Attribute("label"));
```

New assertions, all on `RibbonControlIds.LabelsGroup`:

1. `grpLabels` label is `"Format"`.
2. `boxFormatColumn` is the group's first `box`; `boxStyle="vertical"`; its child ids are exactly `[btnChartTitle, btnThemeSettings, boxCustomStyle]`.
3. `boxCustomStyle` is now `boxStyle="horizontal"`; its child ids are exactly `[lblCustomStyle, ddnCustomStyle]`.
4. The caption `lblCustomStyle` still reads `"Custom style:"`.
5. `Assert.DoesNotContain(doc.Descendants(ns + "group"), g => id == RibbonControlIds.StyleThemeGroup)`.

Why equivalent-or-stronger: it pins the same three controls, the same caption text, and the same drop-down pairing, and adds the new container's id and orientation plus the removal of the old group. The only assertion it drops is "the chart title is not inside Style", which becomes meaningless when the two groups are one; the new ordering assertion (`btnChartTitle` is the merged column's first child) is a stronger statement of the same intent.

**(b) `Chart_group_declares_start_finish_and_scale_rows`**

Current assertion that must move:

```csharp
Assert.Equal(["lblPlotStartDate", "lblPlotFinishDate", "lblPlotTimeScale"], labelIds);
```

New assertions: scope the same exact list to `boxChartDates.Descendants(labelControl)`, then assert `boxChartSize.Descendants(labelControl)` ids are exactly `[lblSize, lblMargin, lblMarginUnit, lblSizeWidth, lblSizeWidthUnit, lblPlotHeight]`. Every check on `chkPlotStartAuto`, `chkPlotFinishAuto`, `edtPlotStartDate` and `edtPlotFinishDate` stays byte-identical.

Why equivalent-or-stronger: the old test only proved the three captions existed somewhere in the group and that no other caption existed. The new test proves each caption is in its named column, which is a stronger placement contract, and it now also pins the Size column's captions.

**(c) `Chart_group_declares_the_time_scale_dropdown`**

Current assertion that must move:

```csharp
Assert.Single(group.Descendants(ns + "dropDown"));
```

New assertions: the group's drop-down ids are exactly `["ddnPlotTimeScale", "ddnSize", "ddnMargin"]`, and exactly one drop-down in the group carries `onAction="OnTimeScaleChange"`. The item labels and item ids (`Month-MM`, `Month-MMM`, `Quarter`, `Week`) stay pinned exactly.

Why equivalent-or-stronger: the original intent was "no second scale control". Counting all drop-downs enforced it only while Chart owned one drop-down. The new assertion states the intent directly, by action name, and additionally pins the two Size drop-downs' membership in the group.

**(d) `PlotSize_group_declares_dimensions_presets_and_margin`**

Current assertions that must move:

```csharp
XElement group = doc.Descendants(ns + "group")
    .Single(element => element.Attribute("id")?.Value == "grpPlotSize");
Assert.Equal("Size", group.Attribute("label")?.Value);
```

New anchor: `XElement box = Assert.Single(doc.Descendants(ns + "box"), e => id == "boxChartSize")`; `Assert.Equal("vertical", boxStyle)`; `group = box.Parent` and assert it is `grpPlotArea`. Every control assertion from `widthBox` onwards is retained verbatim, re-scoped from `group` to `box`.

Why equivalent-or-stronger: the group label assertion is the one assertion that cannot survive (N11), because there is no longer a group labelled "Size"; the other two Chart tests already pin the merged group's label to "Chart". The container's id and `boxStyle` are pinned instead, which is a stricter statement about where the controls live. **No control assertion is dropped.**

**(e) `AddRowRibbonTests.Ribbon_declares_the_data_group_controls`**

Current assertions that must move:

```csharp
Assert.Equal([AddActivitySplit, AddMilestoneSplit, AddElementsSplit, PasteActivitiesSplit],
    splits.Select(element => element.Attribute("id")?.Value));
Assert.Equal(["OnAddActivityClick", "OnAddMilestoneClick", "OnAddDelineatorClick", "OnPasteActivitiesClick"],
    splits.Select(element => element.Elements(ns + "button").First().Attribute("onAction")?.Value));
```

New assertions: append `RibbonControlIds.ColumnsSplitButton` to the id list and `"OnColumnVisibilityToggleAll"` to the action list; keep `Assert.All(splits, size == "large")`, `Assert.Single(button)` and `Assert.Single(menu)`.

Why equivalent-or-stronger: the same structural facts are asserted, with one more split and one more primary action; nothing about the existing four is relaxed.

#### 9.1.3 Tests that must not change, and why they survive the moves

| Test | Assertion that could appear to break | Why it does not |
|---|---|---|
| `Undo_paste_is_gated_by_its_session_getter` | `Assert.Single(doc.Descendants(ns + "button"), id == UndoPaste)` | It queries the whole document, not the Data group; the menu row is still a `button` |
| `The_columns_control_is_a_split_button_whose_menu_rows_are_the_columns` | split structure and menu rows | Queries by id, not by group; the split and its menu are unchanged |
| `The_columns_split_button_carries_the_single_gate` | one `getEnabled` on the split | Unchanged attribute; the split's parent changes only |
| `The_export_group_carries_the_actions_and_no_width_input` | `group.Descendants(ns + "button").Single(id == ExportPng)`; `Assert.Empty(editBox/dropDown/labelControl)` | Descendants still find the PNG button inside its split; `spbCopySend` adds no edit box, drop-down or label |
| `Every_actionable_control_carries_a_unique_keytip_and_accessible_description` | every actionable control has a keytip/screentip/supertip | The query is `button`, `toggleButton`, `dropDown`, `checkBox`, `editBox` only — `splitButton`/`menu` are outside it, and every moved control keeps its text |
| `The_sheet_group_puts_the_fix_and_refresh_splits_beside_one_stacked_column` | Sheet children and stack order | Sheet is untouched |
| `Get_started_holds_exactly_the_large_initialise_button` | one large button | Get started is untouched |
| `Plot_measure_row_is_the_width_box_and_the_height_label` | one `GetPlotHeightLabel`; no width label | The label and box keep their ids; only their ancestors change |
| `Ribbon_ids_are_unique_across_the_whole_tab` | global uniqueness | New ids are checked by it; §6.2 lists them and none collides |
| `Every_ribbon_group_declares_the_visible_callback` | every surviving group has `getVisible` | Surviving groups keep it; deleted groups simply cease to exist |
| `The_duration_control_is_a_split_button_with_two_toggles_and_the_settings_row` | Duration split structure | Duration split is untouched |
| `The_three_entity_menus_partition_the_catalogue` | three menus equal the catalogue | Entity menus are not merged |
| `Ribbon_help_text_is_offline_only` | no URL in help text | The SuperTip pass adds prose only |
| `Toggle_button_callbacks_declare_the_pressed_argument`, `RibbonCallbackSignatureTests` | per-element arity | No callback signature changes |
| `CollapseGroupsRibbonTests.The_outline_group_sits_between_data_and_labels` | `data < outline < labels` by group id | `grpLabels` keeps its id and still follows `grpOutline`; the group's label changes, not its id |
| `RibbonStateSnapshotTests` visibility facts | Data/Outline/Get started/Diagnostics visibility by mode | The `IsVisible` predicates are unchanged, except deleting the three removed group ids |
| `check-ribbon-glyphs.ps1` / `check-ribbon-icons.ps1` | XML ↔ catalogue agreement; no `imageMso` | New containers carry no `getImage`; no glyph moves |

### 9.2 Tests that must **not** change (the guard rails)

The same list as §9.1.3, plus the ordered gate pin of §9.1.1: `The_sheet_group_puts_the_fix_and_refresh_splits_beside_one_stacked_column`, `Get_started_holds_exactly_the_large_initialise_button`, `Ribbon_declares_getEnabled_on_exactly_the_gated_controls`, `Ribbon_ids_are_unique_across_the_whole_tab`, `Every_ribbon_group_declares_the_visible_callback`, `Undo_paste_is_gated_by_its_session_getter`, `Plot_measure_row_is_the_width_box_and_the_height_label`, `The_columns_control_is_a_split_button_whose_menu_rows_are_the_columns`, `The_columns_split_button_carries_the_single_gate`, `The_duration_control_is_a_split_button_with_two_toggles_and_the_settings_row`, `The_three_entity_menus_partition_the_catalogue`, `The_export_group_carries_the_actions_and_no_width_input`, `The_export_png_action_is_a_split_button_with_a_target_menu`, `Every_actionable_control_carries_a_unique_keytip_and_accessible_description`, `Ribbon_help_text_is_offline_only`, `Toggle_button_callbacks_declare_the_pressed_argument`, `RibbonCallbackSignatureTests`, `CollapseGroupsRibbonTests`, `RibbonStateSnapshotTests`, `check-ribbon-glyphs.ps1`, `check-ribbon-icons.ps1`.

### 9.3 New assertions — specified for implementation without judgement calls

All of these live in one new file, `tests/GanttCreator.AddIn.Tests/RibbonLayoutContractTests.cs`, and parse `Ribbon.GetCustomUI(WorkbookRibbonId)` — the same string Excel receives — never the file on disk.

**Identity rule used by every test below.** The document uses `id` exclusively. The test first asserts that **no element carries `idQ` or `idMso`**; if that ever changes, the contract fails loudly instead of silently comparing different identity spaces. It then reads `@id` only.

**Command-bearing element names** are exactly `button`, `toggleButton`, `dropDown`, `editBox`, `checkBox`. Separators, labelControls, boxes, menus, splitButtons, tabs and groups are excluded **by element name**, never by position, so adding or moving a separator cannot change the set.

1. **Command-id retention.** Build `HashSet<string>(StringComparer.Ordinal)` from `@id` of every element whose local name is in the command set. Assert `SetEquals` against the committed 73-id baseline, and assert `Count == 73` separately so a duplicated id cannot pass set equality. On failure, report both `expected.Except(actual)` and `actual.Except(expected)` so the missing or extra id is named. **Positive control:** mutate the XML string by deleting one `button` and assert the test reports that id; a second mutation renames one id and asserts both the missing and the extra id are reported.
2. **Callback retention, two separate sets.** `onAction`: distinct `@onAction` values over the whole document, `SetEquals` the committed 46-name baseline, and every name resolves to a `public` method on `GanttRibbon` (the existing name contract already checks resolution; this test pins the set). `onChange`: distinct `@onChange` values, `SetEquals` the committed 4-name baseline, and every element carrying `onChange` has local name `editBox`. **Positive control:** a mutated document with one `onAction` renamed must fail the set comparison and must not be able to hide behind the `onChange` set.
3. **Reachability.** For every element with an `id` attribute in the document — all 148, including the 13 `item` ids — assert the tab element is its ancestor. Report any element whose ancestor chain does not reach `tabGanttCreator`. This is the test that catches an orphaned control moved into a stray container.
4. **Gate retention map (commands and containers).** Build `Dictionary<string, string?>` from id → `@getEnabled` literal (null when absent) for **every command-bearing element plus every `splitButton`**. Assert it equals the committed baseline map. This includes `spbRefresh`, `spbFix`, `spbExportPng`, `spbDurationMode`, `spbColumnVisibility` and the new `spbCopySend`; **no split container is excluded**. The map pins the attribute, not the resolved value; the truth-table arms stay covered by `RibbonStateGateTests` and `RibbonStateSnapshotTests`. Positive control: a mutated document that drops `getEnabled` from one button must fail and name that id.
5. **Group set.** The XML has exactly eight group ids, equal to the committed set. The three removed ids (`grpColumns`, `grpStyleTheme`, `grpPlotSize`) are absent from the XML and from `RibbonControlIds`; deleting their constants makes any surviving reference to them a **compile error**, which is the strongest available guard. No reflection assertion is needed.
6. **Split shape and menu content.** Every `splitButton` has exactly one child that is `button` or `toggleButton` followed by exactly one `menu`; the menu has at least one child. Applies to all ten splits, existing and new.
7. **Menu legality.** No `dropDown`, `editBox` or `comboBox` has a `menu` ancestor. This is the schema constraint that drives the whole design (`§3.8`).
8. **Box nesting guard.** Every `box` element's parent is either a `group` or a `box`. This documents the approved construct (F26) and fails if a future edit invents any other parent, such as a `menu`.

### 9.4 Commands to run

```powershell
# per commit, after staging
pwsh -NoProfile -File scripts/verify-quick.ps1

# after the last commit for the branch, clean tree
pwsh -NoProfile -File scripts/verify.ps1

# live Excel gate (human host) — required for the items below
pwsh -NoProfile -File scripts/verify-office.ps1
```

### 9.5 What only Excel can verify

- That the tab loads with the new structure — including the nested `box` elements that first ship at step 5 — since any RibbonX schema violation fails the load, not the offline tests. If it fails, invoke the §5.3.2 fallback and record which form loaded.
- The **measured** width of the tab at 1366, 1920 and 2560 logical px, and whether one group collapses instead of three. The 2 498 px figure is a model; **this measurement is the only fit evidence this plan offers**.
- That the merged Chart group renders its three rows (date/scale column, Size column) without increasing ribbon height, and that the Format group's three rows align with neighbouring groups. This is the render question the schema citation cannot answer (U7).
- That `btnUndoPaste`'s `getEnabled` is re-queried when the Paste menu opens (U5).
- That a disabled `spbCopySend` closes both the primary and the arrow (its only gate is `READY+G`, so no disabled-primary-with-live-arrow state is designed).
- That `btnOpenLog` is still enabled and clickable on a window with **no workbook** but an existing log file — the ADR-0058 state, and the regression this revision exists to prevent.
- That the Columns recovery split is reachable when every table column is hidden (ADR-0065 D3), now from its new Data position **before** Remove.
- **Not required:** any test of a menu opening beside a disabled primary. Revision 2 designs no such state.

---

## 10. Risks, unknowns and human decisions

### 10.1 Decisions required before implementation

| # | Decision | Why it needs a human | Options |
|---|---|---|---|
| **D1** | **Do the group merges supersede the owner's 2026-11-17 / 2026-12-02 layout rulings?** Labels/Style and Chart/Size were deliberately separated, and four tests pin those shapes. | The merges rewrite deliberate owner decisions and four tests; they are not a pure mechanical reshape. | (a) accept all three merges (this plan); (b) accept Columns→Data and the split demotions, keep Labels/Style and Chart/Size separate — width falls only ~6%; (c) accept Chart/Size only. **If §5.3.2's fallback fires, the result is option (b)-shaped at −5.3% and D1 reopens** |
| **D2** | **Is "fits without overflow" a blocking acceptance criterion?** Under the stated model the after total is **2 498 px**, still above 1920 at 100%; under a 25%-low model it is **~1 874** and fits. Microsoft publishes no numeric budget. | The claim cannot be settled offline; a live measurement is the only evidence. The −29.1% is a model ratio, not a fit | (a) accept the plan and measure in the Office gate; (b) require a guaranteed fit, which forces a second tab or moving settings into dialogs; (c) declare 2560 the supported width |
| **D3** | **May Undo paste leave the top level?** The real cost is not click depth as such: `GetUndoPasteEnabled` is the only visible signal that a paste can still be undone. Inside a closed menu that signal is invisible until the user opens the Paste arrow, and the arrow sits on the fifth control of Data. ADR-0058's recovery clause is about **active-sheet gating**, not click depth, so revision 1's citation of it was wrong; this is a discoverability call, not an ADR conflict. | It is the only demotion of a state-signalling command; the signal is lost from the default surface | (a) move it into the Paste menu as planned, accepting that its availability is invisible until the arrow is opened; (b) keep it top-level and accept +64 px. **The plan recommends (a)** because the supertip now states the disabled condition and the menu row is one click from a split that already exists |
| **D4** | **May Send to PowerPoint be demoted under Copy editable?** Once the arrow is closed, **nothing on the ribbon says "Send to PowerPoint"**: the only visible label is "Copy editable", which names a different command. This is more than "one click deeper". Unlike `spbExportPng`'s projected label, the Copy primary does not state the menu's contents. | Product prominence call, not a technical one; R7.6 treats Send as a headline feature | (a) demote as planned and accept that Send is invisible until the arrow opens; (b) keep two large buttons and accept +150 px. **The plan recommends (a)** only because Copy and Send run the same pipeline, so the split's primary is the safer default; if the owner weights Send's prominence higher, (b) is the honest choice |
| **D5** | **Second tab as the guaranteed-fit alternative.** Splitting into "Build" (Get started, Data, Outline, Format) and "Chart & share" (Chart, Sheet, Export, Diagnostics) fits both tabs at 1366, but adds a tab id, changes `ActivateTab` behaviour after a refresh, and breaks the single-tab pin. | It changes an ADR-0058 behaviour and a pinned contract. | (a) stay single-tab (this plan); (b) adopt two tabs |

### 10.2 Risks

| # | Risk | Mitigation |
|---|---|---|
| R1 | A merged group becomes four rows tall and raises the ribbon height | The Format merge keeps three rows; the Chart merge keeps three; the Office gate measures height |
| R2 | Moving a command into a menu hides it from users who rely on it | Two commands are demoted (Undo paste, Send to PowerPoint). SuperTips name the menu path and state the disabled condition; §10.1 D3/D4 record the discoverability cost rather than hiding it |
| R3 | A nested `box` fails to load or renders badly in the host | Schema legality is proven (F26); the render is checked live at step 5; the §5.3.2 fallback restores the flat document in one edit. If it fires, the width claim drops to −5.3% and D1 reopens |
| R4 | An implementer "fixes" the ordered gate pin because revision 1 said it must change | §9.1 now states the pin changes by zero entries and forbids the edit. A failure there is a signal, not a maintenance task |
| R5 | `docs/REPO-MAP.md` and `docs/02-ARCHITECTURE.md` still describe the older grouping (nine groups; "Data, Chart, Selected Entity, Export, Support") | Update both in step 8; the map is navigation, `AGENTS.md` is authoritative |
| R6 | Width model error makes the stated reduction misleading | Report the ratio and the assumptions, never a bare "fits" claim; §7.4 states both the 2 498 model and the ~1 874 low-model figure |
| R7 | **Pre-existing, surfaced by the review (N9):** `spbRefresh` and `spbFix` declare `getEnabled="GetEnabled"` but have no arm in the truth table, so their arrows stay live beside a disabled primary | Recorded, not fixed here: fixing them changes host behaviour and is outside this layout work item. §9.3 test 4 pins their **attributes** as unchanged, so the new contract does not enshrine a different value. Named follow-up in the work item |

### 10.3 Documentation conflicts found (reported, not resolved)

1. **`docs/REPO-MAP.md`** says the tab is "nine subject-named groups (Get started, Data, Outline, Labels, Style, Chart, Size, Sheet, Diagnostics)" while `Ribbon.xml` declares **eleven** (it omits Columns and Export). The map is stale; the XML is the surface.
2. **`docs/02-ARCHITECTURE.md` §"Ribbon and commands"** lists a first-release grouping of Data, Chart, Selected Entity, Export, Support, including a "Selected Entity" group that does not exist in the XML. It is descriptive prose, not a constraint, but it disagrees with the shipped surface.
3. **`.github/copilot-instructions.md`** is already known to say "only the explicit Refresh command rebuilds the chart", contradicted by `AGENTS.md` and ADR-0050; it is out of scope here but remains a live drift.

---

## 11. Out of scope

- Any new command, option, setting, dialog field or callback. The new ids are layout containers only (`spbCopySend`, `mnuCopySend`, `sepPasteUndo`, `boxFormatColumn`, `boxChartDates`, `boxChartSize`).
- Renaming any command id, callback, group id that survives, gate, or keytip.
- Any change to `RibbonState.IsEnabled` semantics or `RibbonState.IsVisible` predicates (ADR-0056, ADR-0058). The only truth-table edit is deleting the three removed group ids from `IsVisible` and adding `spbCopySend` to the existing `READY+G` arm of `IsEnabled`.
- Fixing the pre-existing `spbRefresh` / `spbFix` container-gate gap (R7 above). The layout work must not silently change when those arrows are live.
- A second tab, custom contextual tabs (not possible for a RibbonX add-in per ADR-0058), Quick Access Toolbar changes.
- Ribbon glyph design, palettes, the Office theme probe (ADR-0063), or the generated glyph catalogue.
- Chart rendering, scene model, worksheet schema, column order (ADR-0059, ADR-0064, ADR-0065), export fidelity, PowerPoint transfer.
- Localisation of labels.
- Any change to `docs/STATUS.md` **by this plan document**; the implementer updates it at step 8, which is implementation-mode responsibility.

---

## 12. Acceptance criteria — restated and met

| Criterion | How this design meets it |
|---|---|
| **No functionality removed** | 73 command-bearing ids before and after; two commands move into a menu but keep id, callback, gate and keytip; §6.1 lists them; §9.3 test 1 enforces the set with positive controls. Nothing is condensed away: every command that existed still exists |
| **Every command still reachable** | §6.3 maps every moved control to its new path; §6.4 proves no state lost a command; §9.3 test 3 walks all 148 ids from the tab |
| **More condensed** | 11 groups → 8; width model 3 522 → 2 498 px (−29.1%); top-level commands 42 → 40; **conditional**: the absolute estimate still exceeds 1920 under the wide model, so the Office gate measures 1366/1920/2560 and D2 records the decision. The plan does not claim a fit it cannot evidence |
| **Intuitive grouping** | Workflow order (set up → author → structure → format → chart → maintain → deliver → support); Columns sits beside the rows it affects; Format is one subject; no merge crosses a `getVisible` predicate. The cost of the two demotions is stated in D3/D4 |
| **Large split buttons where unambiguous** | `spbCopySend` (Copy/Send share one gate and one pipeline) and Undo inside `spbPasteActivities`; **Diagnostics is deliberately not split** because its two commands have different gates, which makes the primary ambiguous. Eight rejected cases with reasons (§5.5) |
| **KeyTips present on all controls** | Already true for all 73 command-bearing controls and pinned by test; the reshape adds none and removes none |
| **No change to command ids or C# callback names** | §6.1 and §6.2; only layout-container ids are added/removed; no C# method is renamed; 46 `onAction` and 4 `onChange` names pinned separately |
| **No change to chart rendering or workbook schema** | Nothing in this plan touches Core, Office, Raster, the scene model, `RibbonState` facts, or the configuration worksheet |
| **Work item exists** | [`R5.27-ribbon-layout-reshape.md`](../docs/work-items/R5.27-ribbon-layout-reshape.md); D1–D5 are its gate decisions, and this plan plus its review are its design record |
