
# PPTX.align — VBA Add-in for PowerPoint

Precision layout tools for PowerPoint: snap shapes to table cell boundaries, align to reference shapes, audit deck colors/fonts, apply style presets.

---

## Files

| File | Purpose |
|------|---------|
| `modules/MCore.bas` | Unit conversion, color utils, undo/redo engine (10 levels each) |
| `modules/MSnap.bas` | Edge-specific snap engine — move and resize modes |
| `modules/MAlign.bas` | Align-to-reference — align edges, match width/height |
| `modules/MColors.bas` | Color audit — scan deck, extract theme, find/fix outliers |
| `modules/MStyles.bas` | Style system — presets stored in CustomDocumentProperties |
| `modules/MAudit.bas` | Deck audit — colors, fonts, style drift |
| `modules/MRibbon.bas` | Entry points: TogglePanel, Quick* macros, Auto_Open/Close |
| `classes/CAppEvents.cls` | Selection change listener |
| `forms/UFPanel_code.txt` | Main panel — 3 tabs: Edit, Audit, Styles |
| `forms/UFStyles_code.txt` | Style management dialog (modal) |

---

## Setup

### Automated build (recommended)

```powershell
powershell -ExecutionPolicy Bypass -File Build-PPTM.ps1
```

Creates `pptx-align.pptm`. Open it, **Alt+F8**, run `TogglePanel`.

**Prerequisite:** PowerPoint > File > Options > Trust Center > Trust Center Settings > Macro Settings > check **Trust access to the VBA project object model**.

### Manual import

1. Open/create a `.pptm`, press **Alt+F11**
2. **File > Import File** for each `.bas` and `.cls` file
3. **Insert > UserForm**: create `UFPanel` (276x500) and `UFStyles` (340x360)
4. Paste code from `.txt` files into each form's code window
5. Save, **Alt+F8** > `TogglePanel`

---

## Usage

### Edit Tab
- **Move L/R/T/B** — slide shape so one edge aligns to nearest table grid line or shape edge
- **Resize L/R/T/B** — stretch/shrink one edge to nearest target, opposite edge anchored
- **Threshold** — 15/25/50/100pt toggle buttons
- **Set Ref / Clear** — choose a reference shape
- **L/T/R/B/W/H/=** — align edges or match size to reference (multi-select supported)

### Audit Tab
- **Check Colors** — scans all shapes, shows unique color list + near-theme outliers in MsgBox
- **Check Fonts** — lists all fonts and sizes, flags non-standard fonts
- **Fix Color Outliers** — snaps outlier colors to nearest theme color (with confirmation)
- **Full Report** — runs all audits (color + font + style drift)

### Styles Tab
- **Text presets**: Title, Header, Body, Caption, KPI Lg, KPI Lbl, Tbl Head, Tbl Body
- **Shape presets**: Card, Accent, Dark Hd, Highlight
- **Paragraph presets**: Body, Bullet, Center, Right #
- **Manage Styles...** — opens dialog to add/edit/delete custom styles

### Quick Actions (Alt+F8)
`QuickSnapLeft/Right/Top/Bottom`, `QuickResizeLeft/Right/Top/Bottom`, `QuickUndo`, `QuickRedo`, `QuickAudit`
