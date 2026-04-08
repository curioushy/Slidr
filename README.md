# Slidr — Precision Layout Tools for PowerPoint

A VBA add-in that adds a **Slidr** ribbon tab to PowerPoint with tools for snapping, aligning, auditing, styling, and cleaning your slides.

---

## Installation

### Build from source

```powershell
powershell -ExecutionPolicy Bypass -File Build-Slidr.ps1
```

This creates `Slidr.pptm`. Open it and the **Slidr** tab appears after **View** in the ribbon.

**Prerequisite:** PowerPoint > File > Options > Trust Center > Trust Center Settings > Macro Settings > check **Trust access to the VBA project object model**.

### Load on every launch

Save `Slidr.pptm` to your PowerPoint startup folder so it loads automatically:

```
%AppData%\Microsoft\PowerPoint\STARTUP\
```

---

## Ribbon Groups

The Slidr tab contains 11 groups, arranged left to right:

### 1. Edit

| Button | Description |
|--------|-------------|
| **Undo** | Undo the last Slidr action (up to 10 levels) |
| **Redo** | Redo a previously undone action |
| **Results** | Toggle the floating results panel (shows audit output, reports) |

### 2. Snap to Shapes

Moves or resizes a shape edge to the nearest neighbouring shape boundary.

| Control | Description |
|---------|-------------|
| **Snap to** dropdown | Select an action — **Position** (Left/Right/Top/Bottom) moves the shape; **Resize** (Left/Right/Top/Bottom) stretches/shrinks one edge while anchoring the opposite |
| **Threshold** dropdown | Set the snap search radius: 10, 20, 30, **50** (default), 70, 100, or 150 points |

### 3. Align to Ref

Aligns selected shapes to a reference shape you designate.

| Control | Description |
|---------|-------------|
| **Set Ref** | Designate the currently selected shape as the reference |
| **Clear Ref** | Remove the reference designation |
| **Align** dropdown | **Position** — align Left/Top/Right/Bottom edge to the reference. **Size** — match Width, Height, or both (Match All) |

### 4. Text

| Control | Description |
|---------|-------------|
| **Case** menu | Change text case: UPPER, lower, Title, or Sentence — preserves per-run formatting (bold, color, size) |
| **Replace Font** | Scan the entire deck for fonts, then find and replace a specific font across all slides and tables |

### 5. Layout

| Control | Description |
|---------|-------------|
| **Arrange** menu | **Distribute H/V** — even spacing. **Swap** — exchange positions of two shapes. **Stack H/V** — remove gaps. **Grid** — arrange into rows and columns |
| **Resize to 1st** menu | **Match Width/Height** — match to the first selected shape. **Scale Up/Down** — scale all selected shapes by +/-10% |
| **Centralise to Slide** menu | **Centre H** — horizontal centre. **Centre V** — vertical centre. **Centre Both** — dead centre on slide |
| **Transform** menu | **Rotate 90 CW/CCW**, **Reset Rotation**, **Flip Horizontal/Vertical**, **Replace Shape Type** (choose from 12 basic shapes) |
| **Select** menu | Select all shapes on the current slide that share a property with the selected shape: **Fill colour**, **Outline colour**, **Font Size**, or **Font Name** |

### 6. Table

Enabled when a table shape is selected.

| Control | Description |
|---------|-------------|
| **Equalize** menu | Make all **Row Heights** or **Column Widths** equal |
| **Borders** menu | Set borders to **None**, **Outer Only**, or **All** |
| **Weight** menu | Set border weight: 0.5, 1.0, 1.5, or 2.0 pt |
| **Dark Hdr** | Apply a dark header row (navy background, white text) |
| **Convert** menu | **Explode to Shapes** — break a table into individual shapes. **Implode to Table** — combine selected shapes into a table |

### 7. Slide

| Control | Description |
|---------|-------------|
| **Layout** menu | **Copy Layout** — capture shape positions from the current slide. **Apply This** — replay to current slide. **Apply All** — replay to all slides. **Clear** — discard captured layout |
| **Sync** menu | **Sync Titles/Bodies/Page #/Footers** — standardise placeholder formatting across slides. **Sync Masters** — push positions to all slide masters. **Enforce Ftrs** — force footer and page number visibility |
| **Agenda** menu | **Generate Agenda** — create an agenda slide from section names. **Refresh Agenda** — update an existing agenda slide |
| **Clean** menu | **Clear Notes** — remove all speaker notes. **Hidden Slides** — report which slides are hidden. **Unhide All** — unhide all hidden slides. **Remove Metadata** — strip author, company, and comments |

### 8. Picture

| Button | Description |
|--------|-------------|
| **Reset 100%** | Remove crop and restore the image to its original size |
| **Reset Ratio** | Restore the original aspect ratio at the current width |
| **Fit to Shape** | Fill the frame with no distortion (cover crop) |
| **Compress** | Show picture count and compression guidance |

### 9. Styles

Apply saved style presets to shapes with one click.

| Control | Description |
|---------|-------------|
| **Text** menu | Apply text formatting presets: Title, Header, Body, Caption, KPI Large, KPI Label, Table Header, Table Body |
| **Shape** menu | Apply shape formatting presets: Card, Accent, Dark Header, Highlight |
| **Para** menu | Apply paragraph presets: Body, Bullet, Center, Right Number |
| **Table** menu | **Capture from Table** — read formatting from a selected table and save as a named style. **Apply Table Style** — apply a saved table style to a table |
| **Manage** | Open the style manager dialog to browse, add, edit, and delete styles across all 4 categories (Text, Shape, Paragraph, Table). Includes colour swatches, a Windows colour picker, and a sectioned table style editor with preview |

### 10. Master

| Button | Description |
|--------|-------------|
| **List** | Show a summary of all slide masters and their layouts |
| **Del Unused** | Delete slide masters not used by any slide |
| **Consolidate** | Move all slides to the first master |
| **Sync Fonts** | Push font settings to all master placeholders |

### 11. Audit

| Control | Description |
|---------|-------------|
| **Check** menu | **Check Colors** — list all unique colours and flag near-theme outliers. **Check Fonts** — list all fonts and flag non-standard ones. **Accessibility** — check for missing alt text and small font sizes. **Bounds** — find shapes outside the slide boundary. **Full Report** — run all checks at once |
| **Fix** menu | **Fix Colors** — snap outlier colours to the nearest theme colour. **Fix Fonts** — replace all non-standard fonts with Calibri. **Replace Color** — find and replace a specific colour deck-wide. **Strip Animations** — remove all animations from all slides |

---

## Table Styles

Slidr includes 10 built-in table styles:

| Style | Description |
|-------|-------------|
| corporate-dark | Navy header, white text, light blue banding |
| minimal-gray | Subtle gray header, no banding |
| accent-blue | Blue header, light blue banding |
| dark-charcoal | Charcoal header, light gray banding |
| green-accent | Green header, light green banding |
| warm-earth | Brown header, warm earth tones |
| high-contrast | Black and white, strong borders |
| clean-white | White header, subtle borders only |
| no-header | No header emphasis, alternating rows |
| red-accent | Red header, light red banding |

You can also **capture** any manually formatted table as a reusable style and apply it to other tables.

---

## Build System

The build has two phases:

1. **PowerShell COM automation** — creates a `.pptm`, imports all VBA modules/classes/forms
2. **Python ZIP injection** (`inject_ribbon.py`) — injects the custom ribbon XML (`customUI14.xml`) into the `.pptm` package

---

## Project Structure

```
Build-Slidr.ps1              Build script
inject_ribbon.py             Ribbon XML injector
Slidr.pptm                   Built output (generated)
pptx-align/
  customUI/
    customUI14.xml            Ribbon definition (11 groups)
  modules/
    MCore.bas                 Core utilities, undo/redo, colour helpers, Windows colour picker API
    MSnap.bas                 Edge-specific snap engine
    MAlign.bas                Align-to-reference engine
    MText.bas                 Text case transforms, find/replace font
    MDistribute.bas           Distribute, stack, swap, grid, scale, centre, select-similar
    MShape.bas                Rotate, flip, replace shape type
    MColors.bas               Colour audit, outlier detection, colour replace
    MAudit.bas                Font audit, boundary check, accessibility, animation removal
    MStyles.bas               Style presets (text/shape/para/table), table capture/apply
    MTable.bas                Table tools (equalize, borders, explode/implode, dark header)
    MSlide.bas                Layout capture/apply, sync placeholders, enforce footers
    MMaster.bas               Master management (list, delete, consolidate, sync fonts)
    MAgenda.bas               Agenda slide generation
    MPicture.bas              Picture reset, aspect ratio, fit, compress
    MClean.bas                Notes cleaner, hidden slide report, metadata removal
    MRibbonUI.bas             All ribbon callback handlers
    MRibbon.bas               Entry points, Auto_Open/Close
  classes/
    CAppEvents.cls            Selection change listener
  forms/
    UFResults_code.txt        Floating results panel (modeless)
    UFStyles_code.txt         Style manager dialog (modal)
```
