# Slidr — Project Instructions

## What This Is
PowerPoint VBA add-in (`Slidr.pptm`) providing precision layout tools via a **custom ribbon tab**. Features: snap-to-table-cell, align-to-reference, color/font audit, style presets, table formatting, slide sync, and master management.

## Full Specs
See `SLIDR_SPECS.md` for complete architecture, module API, and gotchas.

## Architecture Summary
- **Ribbon UI**: `pptx-align/customUI/customUI14.xml` → Slidr tab with 8 groups (Snap, Align, Layout, Audit, Table, Slide, Styles, Master)
- **Callbacks**: `pptx-align/modules/MRibbonUI.bas` — all `onAction`/`getEnabled`/`getLabel` handlers
- **12 modules**: MCore, MSnap, MAlign, MDistribute, MColors, MAudit, MTable, MSlide, MMaster, MStyles, MRibbon, MRibbonUI
- **1 class**: `CAppEvents.cls` — selection change listener
- **2 forms**: UFResults (340×280, modeless, audit output), UFStyles (340×360, modal)

## Build
```
powershell -ExecutionPolicy Bypass -File Build-Slidr.ps1
```
Two phases: COM automation (imports modules/forms) → Python ZIP injection (`inject_ribbon.py` injects customUI14.xml).

## Critical Rules
1. **All ribbon callbacks**: use `As Object`, never `As IRibbonControl` — causes compile errors
2. **Ribbon XML**: no `<box>`, `<separator>`, `enabled="false"`, `size="normal"` — silently hides entire tab
3. **`size="large"`** on buttons/menus is fine
4. **Python ZIP injection only** — PowerShell ZipArchive corrupts files
5. **CRLF line endings** on all .bas/.cls/.txt files
6. **`<dropDown>` signature**: `Sub Name(control As Object, selectedId As String, selectedIndex As Long)`
7. **VBA compile errors** kill all ribbon callbacks silently — tab disappears with no message
8. If ribbon disappears: open VBA editor → Debug → Compile VBAProject to find the error

## Key Files
| File | Purpose |
|------|---------|
| `Build-Slidr.ps1` | Main build script |
| `inject_ribbon.py` | Phase 2: ZIP injection |
| `pptx-align/customUI/customUI14.xml` | Ribbon definition |
| `pptx-align/customUI/customUI14_working.xml` | Last known good ribbon backup |
| `pptx-align/modules/MRibbonUI.bas` | All ribbon callbacks |
| `SLIDR_SPECS.md` | Full specs, API reference, gotchas |
