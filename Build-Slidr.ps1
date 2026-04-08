# Build-PPTM.ps1 - Assembles Slidr VBA modules into a ready-to-use .pptm file
# Run: powershell -ExecutionPolicy Bypass -File Build-PPTM.ps1
#
# Prerequisites: PowerPoint must be installed. Macros must be allowed.
# Output: Slidr.pptm in the same directory as this script.

$ErrorActionPreference = "Stop"
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$srcDir = Join-Path $scriptDir "pptx-align"
$outFile = Join-Path $scriptDir "Slidr.pptm"

# Resolve source paths
$modules = @(
    (Join-Path $srcDir "modules\MCore.bas"),
    (Join-Path $srcDir "modules\MSnap.bas"),
    (Join-Path $srcDir "modules\MAlign.bas"),
    (Join-Path $srcDir "modules\MColors.bas"),
    (Join-Path $srcDir "modules\MStyles.bas"),
    (Join-Path $srcDir "modules\MAudit.bas"),
    (Join-Path $srcDir "modules\MTable.bas"),
    (Join-Path $srcDir "modules\MSlide.bas"),
    (Join-Path $srcDir "modules\MMaster.bas"),
    (Join-Path $srcDir "modules\MDistribute.bas"),
    (Join-Path $srcDir "modules\MAgenda.bas"),
    (Join-Path $srcDir "modules\MPicture.bas"),
    (Join-Path $srcDir "modules\MText.bas"),
    (Join-Path $srcDir "modules\MShape.bas"),
    (Join-Path $srcDir "modules\MClean.bas"),
    (Join-Path $srcDir "modules\MRibbonUI.bas"),
    (Join-Path $srcDir "modules\MRibbon.bas")
)
$classFile      = Join-Path $srcDir "classes\CAppEvents.cls"
$resultsFormCode = Join-Path $srcDir "forms\UFResults_code.txt"
$stylesFormCode  = Join-Path $srcDir "forms\UFStyles_code.txt"
$customUIFile    = Join-Path $srcDir "customUI\customUI14.xml"
$injectScript    = Join-Path $scriptDir "inject_ribbon.py"

# Verify all source files exist
$allFiles = $modules + @($classFile, $resultsFormCode, $stylesFormCode, $customUIFile, $injectScript)
foreach ($f in $allFiles) {
    if (-not (Test-Path $f)) {
        Write-Error "Missing source file: $f"
        exit 1
    }
}

Write-Host "Starting PowerPoint COM automation..." -ForegroundColor Cyan

$ppt = $null
$pres = $null
try {
    $ppt = New-Object -ComObject PowerPoint.Application
    $ppt.Visible = [Microsoft.Office.Core.MsoTriState]::msoTrue

    # Create a new blank presentation
    $pres = $ppt.Presentations.Add()

    # Add one blank slide so the file isn't empty
    $layout = $pres.SlideMaster.CustomLayouts.Item(7)  # Blank layout
    $pres.Slides.AddSlide(1, $layout) | Out-Null

    $vbProj = $pres.VBProject

    # --- Import standard modules (.bas) ---
    foreach ($mod in $modules) {
        Write-Host "  Importing module: $(Split-Path -Leaf $mod)" -ForegroundColor Green
        $vbProj.VBComponents.Import($mod) | Out-Null
    }

    # --- Import class module (.cls) ---
    Write-Host "  Importing class: $(Split-Path -Leaf $classFile)" -ForegroundColor Green
    $vbProj.VBComponents.Import($classFile) | Out-Null

    # --- Create UFResults UserForm and inject code ---
    Write-Host "  Creating UserForm: UFResults" -ForegroundColor Green
    $uf = $vbProj.VBComponents.Add(3)  # vbext_ct_MSForm = 3
    $uf.Name = "UFResults"
    $uf.Properties.Item("Caption").Value = "Slidr Results"
    $uf.Properties.Item("Width").Value = 340
    $uf.Properties.Item("Height").Value = 280

    $code = Get-Content -Path $resultsFormCode -Raw -Encoding UTF8
    $codeModule = $uf.CodeModule
    if ($codeModule.CountOfLines -gt 0) {
        $codeModule.DeleteLines(1, $codeModule.CountOfLines)
    }
    $codeModule.AddFromString($code)

    # --- Create UFStyles UserForm and inject code ---
    Write-Host "  Creating UserForm: UFStyles" -ForegroundColor Green
    $uf2 = $vbProj.VBComponents.Add(3)  # vbext_ct_MSForm = 3
    $uf2.Name = "UFStyles"
    $uf2.Properties.Item("Caption").Value = "Manage Styles"
    $uf2.Properties.Item("Width").Value = 340
    $uf2.Properties.Item("Height").Value = 440

    $code2 = Get-Content -Path $stylesFormCode -Raw -Encoding UTF8
    $codeModule2 = $uf2.CodeModule
    if ($codeModule2.CountOfLines -gt 0) {
        $codeModule2.DeleteLines(1, $codeModule2.CountOfLines)
    }
    $codeModule2.AddFromString($code2)

    # --- Save as .pptm ---
    # ppSaveAsOpenXMLPresentationMacroEnabled = 25
    if (Test-Path $outFile) { Remove-Item $outFile -Force }
    $pres.SaveAs($outFile, 25)
    Write-Host "  COM save complete." -ForegroundColor Green

} catch {
    Write-Error ('Build failed: ' + $_.Exception.Message)
    Write-Host ""
    Write-Host "If you see 'Programmatic access to Visual Basic Project is not trusted':" -ForegroundColor Yellow
    Write-Host "  1. Open PowerPoint > File > Options > Trust Center > Trust Center Settings" -ForegroundColor Yellow
    Write-Host "  2. Macro Settings > Check 'Trust access to the VBA project object model'" -ForegroundColor Yellow
    Write-Host "  3. Re-run this script" -ForegroundColor Yellow
    exit 1
} finally {
    if ($pres) {
        try { $pres.Close() } catch {}
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) | Out-Null
    }
    if ($ppt) {
        try { $ppt.Quit() } catch {}
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) | Out-Null
    }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}

# ============================================================
# Phase 2: Inject customUI14.xml via Python (clean ZIP rewrite)
# ============================================================
Write-Host ""
Write-Host "Injecting ribbon XML via Python..." -ForegroundColor Cyan

$result = & python $injectScript $outFile $customUIFile 2>&1
Write-Host ("  " + $result) -ForegroundColor Green

if ($LASTEXITCODE -ne 0) {
    Write-Error "Ribbon injection failed."
    exit 1
}

Write-Host ""
Write-Host "Build complete: $outFile" -ForegroundColor Green
Write-Host "Open Slidr.pptm - the Slidr ribbon tab should appear after View." -ForegroundColor Yellow
