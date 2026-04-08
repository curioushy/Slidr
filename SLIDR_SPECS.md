# Slidr - Project Specs

## Overview
PowerPoint VBA add-in providing precision layout tools via a **custom ribbon tab**. Features: snap-to-table-cell, align-to-reference, color/font audit, style presets, table formatting, slide sync, master management, and power layout tools. Built as a `.pptm` file with injected `customUI14.xml`.

## Architecture

### Module Hierarchy
```
MRibbon.bas          Entry points (Auto_Open, Auto_Close)
  |
  +-- CAppEvents.cls       Selection change listener (WithEvents App)
  |
  +-- MRibbonUI.bas         Ribbon callback router (all onAction/getEnabled/getLabel)
  |     |
  |     +-- MSnap.bas       Edge-specific snap engine (move + resize)
  |     +-- MAlign.bas      Align-to-reference (multi-select, batch undo)
  |     +-- MDistribute.bas Power tools (distribute, swap, center, grid, scale group, select-similar)
  |     +-- MText.bas       Text case transforms + find/replace font
  |     +-- MShape.bas      Rotate, flip, replace shape type
  |     +-- MColors.bas     Color audit, outlier detection, fix, replace color
  |     +-- MAudit.bas      Deck audit (colors + fonts + boundary + strip animations + accessibility)
  |     +-- MTable.bas      Table utilities (equalize, borders, weights, header style, explode/implode)
  |     +-- MSlide.bas      Slide tools (layout copy/apply, sync placeholders, enforce footers, agenda)
  |     +-- MAgenda.bas     Agenda/TOC slide generator (from section names)
  |     +-- MPicture.bas    Picture utilities (reset, aspect ratio, fit, compress report)
  |     +-- MClean.bas      Deck cleaning (clear notes, hidden slides, remove metadata)
  |     +-- MMaster.bas     Slide master management (list, delete unused, consolidate, sync)
  |     +-- MStyles.bas     Style system (CustomDocumentProperties storage)
  |     +-- MCore.bas       Utilities + undo/redo engine + Windows color picker API
  |
  +-- UFResults              Modeless results panel (340x280) for audit/master text output
  +-- UFStyles               Modal style management dialog (340x360)
```

### Ribbon Groups (customUI14.xml)
```
Slidr tab (insertAfterMso="TabView", keytip="L")
  |
  +-- Edit           Undo, Redo, Results toggle  [always first — never collapses]
  +-- Snap to Shapes Combined action dropdown (Position L/R/T/B + Resize L/R/T/B), threshold dropdown (10-150pt)
  +-- Align          Set/Clear Ref, ref label, L/T/R/B/W/H/=
  +-- Text           Case menu (UPPER/lower/Title/Sentence), Replace Font
  +-- Layout         Arrange menu (Dist H/V, Swap, Stack H/V, Grid)
  |                  Resize menu (=W, =H, Scale +10%/-10%)
  |                  Center menu (Ctr H/V/Both)
  |                  Transform menu (Rotate CW/CCW, Reset, Flip H/V, Replace Shape)
  |                  Select menu (by Fill/Outline/Font Size/Font Name)
  +-- Audit          Check menu (Colors/Fonts/Accessibility/Bounds/Full Report)
  |                  Fix menu (Fix Colors/Fonts, Replace Color, Strip Animations)
  +-- Table          Equalize menu (Rows/Cols), Borders menu (None/Outer/All), Weight menu (0.5/1/1.5/2)
  |                  Dark Hdr button, Convert menu (Explode/Implode), info label
  +-- Slide          Layout menu (Copy/Clear/Apply This/Apply All), capture label
  |                  Sync menu (Titles/Bodies/Page#/Footers/Masters/Enforce Ftrs)
  |                  Agenda menu (Generate/Refresh)
  |                  Clean menu (Clear Notes/Hidden Slides/Unhide All/Remove Metadata)
  +-- Picture        Reset 100%, Reset Ratio, Fit to Shape, Compress
  +-- Styles         Text menu (8 presets), Shape menu (4 presets), Para menu (4 presets), Manage
  +-- Master         List, Del Unused, Consolidate, Sync Fonts
```

### Build System
**Two-phase build** via `Build-Slidr.ps1`:
1. **Phase 1 - COM automation**: Creates blank .pptm, imports 15 .bas modules + 1 .cls class, creates 2 UserForms (UFResults 340x280, UFStyles 340x360) with injected code
2. **Phase 2 - Python ZIP injection** (`inject_ribbon.py`): Rewrites the .pptm ZIP cleanly to add `customUI/customUI14.xml`, update `_rels/.rels` relationship, and update `[Content_Types].xml`

**Output**: `Slidr.pptm`

**Module count**: 20 modules (17 .bas + 1 .cls + 2 UserForms)

### Key Patterns
- **All ribbon callbacks use `As Object`** (not `IRibbonControl`) to avoid Office type library dependency
- **Tag-based routing**: `control.Tag` passes parameters to shared handlers (e.g., OnSnapMove, OnAlign)
- **Flat XML only**: No `<box>`, `<separator>`, `enabled="false"`, or `size="normal"` — PowerPoint silently rejects these and hides the entire tab. `size="large"` on buttons/menus is fine.
- **Python ZIP injection**: PowerShell ZipArchive update mode corrupts files; Python zipfile rewrite is reliable
- **UFResults panel** for text-heavy output (audit reports, master summaries)
- **WithEvents** at form module level hooks events for controls inside Frames
- **Undo engine**: Array-based snapshots in Collection stacks. PushUndo clears redo.
- **Style storage**: `CustomDocumentProperties` with prefix `PPTXA_TXT_`, `PPTXA_SHP_`, `PPTXA_PAR_`
- **Shape.Tags** track which styles are applied (for audit drift detection)

## Critical VBA Gotchas (Windows)
1. `Chr()` only handles 0-255 — use `ChrW()` for Unicode (arrows etc.)
2. All .bas/.cls/.txt files MUST have CRLF line endings for VBA import
3. `Font.Spacing` does NOT exist on `TextFrame.TextRange.Font` — use `TextFrame2.TextRange.Font.Spacing`
4. `Dim x As New Collection` inside a loop is hoisted — use explicit `Set x = New Collection`
5. `Dim cell As Cell` shadows the type — always use different variable names
6. `On Error Resume Next` hides all errors — use `On Error GoTo ErrHandler` with MsgBox for user-facing operations
7. PowerShell `Write` tool creates LF files — always convert to CRLF after writing .bas/.cls/.txt files
8. **`IRibbonControl` causes compile errors** — always use `As Object` for ribbon callback parameters
9. **Duplicate Public Sub names across modules** cause "Ambiguous name" compile errors — ensure unique names
10. `Presentation.SlideMasters` is unreliable — use `Presentation.Designs` collection with `.SlideMaster`
11. `Slide.Layout` is a `PpSlideLayout` enum (Long), not an object — use `Slide.CustomLayout`

## Ribbon XML Gotchas (PowerPoint)
1. **`<box>` element silently breaks the ribbon** — PowerPoint hides the entire tab with no error
2. **`<separator>` element silently breaks the ribbon** — same behavior
3. **`enabled="false"` static attribute silently breaks the ribbon** — use `getEnabled` callback instead
4. **`size="normal"` attribute silently breaks the ribbon** — omit it (default is normal)
5. **Any VBA compile error kills all callbacks** — the ribbon tab disappears entirely
6. **`onLoad` callback failure** hides the tab — ensure `OnRibbonLoad` is simple and error-free
7. **Use `_rels/.rels`** (package root) for the customUI relationship, NOT `ppt/_rels/presentation.xml.rels`
8. **Relationship type**: `http://schemas.microsoft.com/office/2007/relationships/ui/extensibility`
9. **Namespace**: `http://schemas.microsoft.com/office/2009/07/customui` (Office 2010+)
10. **`<dropDown>` callback signature**: `Sub Name(control As Object, selectedId As String, selectedIndex As Long)`

## File Conventions
- Modules: `pptx-align/modules/*.bas` (Attribute VB_Name header required)
- Classes: `pptx-align/classes/*.cls` (VERSION + Attribute headers required)
- Form code: `pptx-align/forms/*_code.txt` (plain VBA code, no form headers)
- Ribbon XML: `pptx-align/customUI/customUI14.xml` (flat controls only, no box/separator)
- Build: `Build-Slidr.ps1` (main), `inject_ribbon.py` (ZIP phase)
- Backup XML: `customUI14_working.xml` (last known good ribbon XML)
- Output: `Slidr.pptm` in project root

## Module Public API

### MCore.bas
- `GetSelectedShape() As Shape` — first selected shape or Nothing
- `IsTable(shp As Shape) As Boolean` — checks if shape has a table
- `PushUndo(category, opName, states)` — saves undo snapshot
- `PopUndo()` / `PopRedo()` — restore state
- `HasUndo() As Boolean` / `HasRedo() As Boolean`
- `GetUndoDescription() As String`

### MSnap.bas
- `SnapEdge(edge As String, threshold As Single)` — move edge to nearest target
- `ResizeEdge(edge As String, threshold As Single)` — resize edge to nearest target

### MAlign.bas
- `SetReference()` / `ClearReference()` — manage alignment reference shape
- `HasReference() As Boolean` / `GetRefShapeName() As String`
- `AlignLeft()` / `AlignTop()` / `AlignRight()` / `AlignBottom()`
- `MatchWidth()` / `MatchHeight()` / `MatchSize()`

### MDistribute.bas
- `DistributeHorizontal()` / `DistributeVertical()` — even spacing (3+ shapes)
- `SwapPositions()` — swap 2 shapes
- `MakeSameWidth()` / `MakeSameHeight()` — match to first selected
- `CenterOnSlideH()` / `CenterOnSlideV()` / `CenterOnSlideBoth()`
- `RemoveGapsH()` / `RemoveGapsV()` — edge-to-edge stacking
- `ArrangeGrid()` — auto-sized grid
- `ScaleGroup(factor As Single)` — proportional scale around bounding box centre
- `ScaleGroupUp()` / `ScaleGroupDown()` — 110% / 90% convenience wrappers
- `SelectSimilarFill()` / `SelectSimilarOutline()` / `SelectSimilarFontSize()` / `SelectSimilarFontName()`

### MColors.bas
- `RunColorAudit()` — scan all colors
- `GetUniqueColorSummary() As Collection` / `GetOutlierList() As Collection` / `GetColorCount() As Long`
- `FixAllOutliers()` — snap outliers to nearest theme color

### MAudit.bas
- `CheckFonts() As Variant` — returns Array(report, warningCount)
- `FixAllFonts(fontName As String) As Variant` — returns Array(report, fixCount)
- `CheckBoundary() As Variant` — returns Array(report, outsideCount)
- `RunFullAudit()` / `GetResults() As Collection` / `GetSummary() As String`
- `RemoveAllAnimations() As Long` — remove all entrance/exit/emphasis/motion effects deck-wide

### MTable.bas
- `EqualizeRows()` / `EqualizeColumns()`
- `RemoveBorders()` / `OuterBorderOnly(weight)` / `SetBorderWeight(weight)`
- `StyleHeaderRow(bgColor, fgColor)` — dark header styling
- `ExplodeTable()` — convert each table cell to an individual textbox in place
- `ImplodeToTable()` — convert selected text shapes to a table (asks for column count)
- `GetTableInfo() As String`

### MSlide.bas
- `CopyLayout()` / `ClearCapture()` / `HasCapture() As Boolean` / `GetCaptureInfo() As String`
- `ApplyToCurrentSlide() As Long` / `ApplyToAllSlides() As Long`
- `SyncTitles() As Long` / `SyncBodies() As Long` / `SyncPageNumbers() As Long` / `SyncFooters() As Long`
- `SyncToMasters() As Long`
- `EnforceFooters([fontName], [fontSize]) As Long` — make all footer/date/page# placeholders visible deck-wide

### MAgenda.bas
- `GenerateAgenda()` — scan SectionProperties, insert tagged agenda slide at position 2
- `RefreshAgenda()` — find existing agenda slide and regenerate, or prompt to create

### MPicture.bas
- `ResetPicture()` — remove crop + restore original 100% size
- `ResetAspectRatio()` — fix distorted aspect ratio, keep current width
- `FitToShape()` — cover-mode fill (scale by larger ratio, centre-crop overflow)
- `CompressPictures()` — count pictures, show compression guidance in UFResults
- `IsPicture(shp As Shape) As Boolean`

### MMaster.bas
- `GetMasterSummary() As String`
- `DeleteUnusedMasters() As Long`
- `ConsolidateToFirstMaster() As Long`
- `SyncFontToMasters() As Long`

### MStyles.bas
- `ApplyTextStyle(shp As Shape, styleName As String)`
- `ApplyShapeStyle(shp As Shape, styleName As String)`
- `ApplyParagraphStyle(shp As Shape, styleName As String)`

## Test Workflow
1. Run `Build-Slidr.ps1` (ensure PowerPoint is closed)
2. Open `Slidr.pptm`
3. Click "Enable Content" if prompted
4. Slidr tab appears after View tab
5. Create test deck with tables, shapes, text boxes
6. Test each group's functions
7. If ribbon disappears: check VBA Editor > Debug > Compile VBAProject for errors
