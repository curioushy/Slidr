Attribute VB_Name = "MRibbonUI"
Option Explicit

' ============================================================
' MRibbonUI.bas — Ribbon Callback Router
' ============================================================
' Thin routing layer: ribbon XML onAction/getLabel/getEnabled
' callbacks call into existing modules (MSnap, MAlign, etc.).

Private mRibbon As Object   ' IRibbonUI — captured in OnRibbonLoad
Private mThreshold As Single
Private mSnapResult As String
Private mThresholds As Variant  ' Array: 15, 25, 50, 100

' ============================================================
' Ribbon Load
' ============================================================

Public Sub OnRibbonLoad(ribbon As Object)
    Set mRibbon = ribbon
    mThreshold = 50
End Sub

Private Sub Refresh(Optional ByVal controlId As String = "")
    If mRibbon Is Nothing Then Exit Sub
    On Error Resume Next
    If Len(controlId) > 0 Then
        mRibbon.InvalidateControl controlId
    Else
        mRibbon.Invalidate
    End If
    On Error GoTo 0
End Sub

Private Sub RefreshAll()
    Refresh
End Sub

' ============================================================
' Selection Changed (called from CAppEvents)
' ============================================================

Public Sub OnSelectionChanged(ByVal Sel As Selection)
    ' Invalidate controls that depend on selection state
    RefreshAll
End Sub

' ============================================================
' SNAP — Labels
' ============================================================

' ============================================================
' SNAP — Combined action dropdown (Position + Resize in one)
' ============================================================
' Header items (snapDefault, snapHdrPos, snapHdrRes) are ignored.
' GetSnapActionIndex always returns 0 so the control resets to
' "Snap to:" after each selection — it is a command launcher,
' not a persistent state selector.

Public Sub OnSnapDrop(control As Object, selectedId As String, selectedIndex As Long)
    On Error GoTo E
    Select Case selectedId
        Case "snapPosLeft":   MSnap.SnapEdge   "left",   mThreshold
        Case "snapPosRight":  MSnap.SnapEdge   "right",  mThreshold
        Case "snapPosTop":    MSnap.SnapEdge   "top",    mThreshold
        Case "snapPosBottom": MSnap.SnapEdge   "bottom", mThreshold
        Case "snapResLeft":   MSnap.ResizeEdge "left",   mThreshold
        Case "snapResRight":  MSnap.ResizeEdge "right",  mThreshold
        Case "snapResTop":    MSnap.ResizeEdge "top",    mThreshold
        Case "snapResBottom": MSnap.ResizeEdge "bottom", mThreshold
        Case Else:            Exit Sub   ' header rows — do nothing
    End Select
    mSnapResult = MCore.GetUndoDescription()
    RefreshAll
    Exit Sub
E:  mSnapResult = "Error: " & Err.Description
    Refresh "lblSnapResult"
End Sub

Public Sub GetSnapActionIndex(control As Object, ByRef index As Variant)
    index = 0   ' Always show "Snap to:" as the displayed text
End Sub

' ============================================================
' SNAP — Threshold dropdown (10/20/30/50/70/100/150 pt)
' ============================================================

Public Sub OnThresholdDrop(control As Object, selectedId As String, selectedIndex As Long)
    If IsEmpty(mThresholds) Then mThresholds = Array(10, 20, 30, 50, 70, 100, 150)
    If selectedIndex >= 0 And selectedIndex <= 6 Then
        mThreshold = CSng(mThresholds(selectedIndex))
    End If
    RefreshAll
End Sub

Public Sub GetThresholdIndex(control As Object, ByRef index As Variant)
    If IsEmpty(mThresholds) Then mThresholds = Array(10, 20, 30, 50, 70, 100, 150)
    Dim i As Long
    For i = 0 To 6
        If CSng(mThresholds(i)) = mThreshold Then index = i: Exit Sub
    Next i
    index = 3   ' default to 50pt
End Sub

Public Sub GetSnapResultLabel(control As Object, ByRef label As Variant)
    If Len(mSnapResult) > 0 Then
        label = mSnapResult
    Else
        label = " "
    End If
End Sub

' ============================================================
' ALIGN — Set/Clear Reference
' ============================================================

Public Sub OnSetRef(control As Object)
    MAlign.SetReference
    RefreshAll
End Sub

Public Sub OnClearRef(control As Object)
    MAlign.ClearReference
    RefreshAll
End Sub

Public Sub GetAlignEnabled(control As Object, ByRef enabled As Variant)
    enabled = MAlign.HasReference()
End Sub

' ============================================================
' ALIGN — Dropdown launcher (like Snap)
' ============================================================

Public Sub OnAlignDrop(control As Object, selectedId As String, selectedIndex As Long)
    On Error GoTo E
    Select Case selectedId
        Case "alnLeft":   MAlign.AlignLeft
        Case "alnTop":    MAlign.AlignTop
        Case "alnRight":  MAlign.AlignRight
        Case "alnBottom": MAlign.AlignBottom
        Case "alnWidth":  MAlign.MatchWidth
        Case "alnHeight": MAlign.MatchHeight
        Case "alnSize":   MAlign.MatchSize
        Case Else:        Exit Sub   ' header rows — do nothing
    End Select
    RefreshAll
    Exit Sub
E:  MsgBox "Align error: " & Err.Description, vbExclamation
End Sub

Public Sub GetAlignActionIndex(control As Object, ByRef index As Variant)
    index = 0   ' Always show "Align:" as the displayed text
End Sub

' ============================================================
' LAYOUT — Power Tools
' ============================================================

Public Sub OnDistH(control As Object):  MDistribute.DistributeHorizontal: RefreshAll: End Sub
Public Sub OnDistV(control As Object):  MDistribute.DistributeVertical:   RefreshAll: End Sub
Public Sub OnSwap(control As Object):   MDistribute.SwapPositions:        RefreshAll: End Sub
Public Sub OnSameW(control As Object):  MDistribute.MakeSameWidth:        RefreshAll: End Sub
Public Sub OnSameH(control As Object):  MDistribute.MakeSameHeight:       RefreshAll: End Sub
Public Sub OnCtrH(control As Object):   MDistribute.CenterOnSlideH:       RefreshAll: End Sub
Public Sub OnCtrV(control As Object):   MDistribute.CenterOnSlideV:       RefreshAll: End Sub
Public Sub OnCtrXY(control As Object):  MDistribute.CenterOnSlideBoth:    RefreshAll: End Sub
Public Sub OnStackH(control As Object): MDistribute.RemoveGapsH:          RefreshAll: End Sub
Public Sub OnStackV(control As Object): MDistribute.RemoveGapsV:          RefreshAll: End Sub
Public Sub OnGrid(control As Object):      MDistribute.ArrangeGrid:      RefreshAll: End Sub
Public Sub OnScaleUp(control As Object):   MDistribute.ScaleGroupUp:    RefreshAll: End Sub
Public Sub OnScaleDown(control As Object): MDistribute.ScaleGroupDown:  RefreshAll: End Sub

Public Sub OnSelFill(control As Object): MDistribute.SelectSimilarFill:     End Sub
Public Sub OnSelLine(control As Object): MDistribute.SelectSimilarOutline:  End Sub
Public Sub OnSelSize(control As Object): MDistribute.SelectSimilarFontSize: End Sub
Public Sub OnSelFont(control As Object): MDistribute.SelectSimilarFontName: End Sub

' ============================================================
' AUDIT
' ============================================================

Public Sub OnChkColors(control As Object)
    On Error GoTo E
    MColors.RunColorAudit
    Dim summary As Collection: Set summary = MColors.GetUniqueColorSummary()
    Dim outliers As Collection: Set outliers = MColors.GetOutlierList()
    Dim total As Long: total = MColors.GetColorCount()

    Dim txt As String
    txt = "COLOR AUDIT" & vbCrLf
    txt = txt & "Instances : " & total & vbCrLf
    txt = txt & "Unique    : " & summary.Count & vbCrLf
    txt = txt & "Outliers  : " & outliers.Count & vbCrLf
    txt = txt & String(36, "-") & vbCrLf
    If summary.Count > 0 Then
        txt = txt & "ALL COLORS:" & vbCrLf
        Dim i As Long, mx As Long: mx = summary.Count: If mx > 30 Then mx = 30
        For i = 1 To mx
            txt = txt & "  " & CStr(summary(i)(0)) & "  x" & CStr(summary(i)(1)) & vbCrLf
        Next i
    End If
    If outliers.Count > 0 Then
        txt = txt & vbCrLf & "OUTLIERS:" & vbCrLf
        Dim o As Variant
        For Each o In outliers
            txt = txt & "  " & CStr(o(0)) & " -> " & CStr(o(2)) & "  d=" & CStr(o(4)) & "  x" & CStr(o(1)) & vbCrLf
        Next o
    End If
    ShowResults txt, total & " inst, " & outliers.Count & " outliers"
    Exit Sub
E:  ShowResults "Error: " & Err.Description, "Error"
End Sub

Public Sub OnChkFonts(control As Object)
    On Error GoTo E
    Dim info As Variant: info = MAudit.CheckFonts()
    ShowResults CStr(info(0)), CStr(info(1)) & " warning(s)"
    Exit Sub
E:  ShowResults "Error: " & Err.Description, "Error"
End Sub

Public Sub OnFixColors(control As Object)
    On Error GoTo E
    MColors.RunColorAudit
    Dim outliers As Collection: Set outliers = MColors.GetOutlierList()
    If outliers.Count = 0 Then ShowResults "No outliers found.", "0 outliers": Exit Sub
    If MsgBox("Fix " & outliers.Count & " outlier(s)?", vbYesNo + vbQuestion, "Fix Colors") = vbNo Then Exit Sub
    MColors.FixAllOutliers
    ShowResults "Fixed " & outliers.Count & " outlier(s).", "Fixed " & outliers.Count
    RefreshAll
    Exit Sub
E:  ShowResults "Error: " & Err.Description, "Error"
End Sub

Public Sub OnFixFonts(control As Object)
    On Error GoTo E
    If MsgBox("Replace all non-standard fonts with Calibri?", vbYesNo + vbQuestion, "Fix Fonts") = vbNo Then Exit Sub
    Dim result As Variant: result = MAudit.FixAllFonts("Calibri")
    ShowResults CStr(result(0)), CStr(result(1)) & " fixed"
    Exit Sub
E:  ShowResults "Error: " & Err.Description, "Error"
End Sub

Public Sub OnBounds(control As Object)
    On Error GoTo E
    Dim result As Variant: result = MAudit.CheckBoundary()
    ShowResults CStr(result(0)), CStr(result(1)) & " outside"
    Exit Sub
E:  ShowResults "Error: " & Err.Description, "Error"
End Sub

Public Sub OnStripAnimations(control As Object)
    On Error GoTo E
    If MsgBox("Remove ALL animations from ALL slides?", vbYesNo + vbQuestion, "Strip Animations") = vbNo Then Exit Sub
    Dim n As Long: n = MAudit.RemoveAllAnimations()
    MsgBox "Removed " & n & " animation effect(s).", vbInformation, "Strip Animations"
    RefreshAll
    Exit Sub
E:  MsgBox "Strip animations error: " & Err.Description, vbExclamation
End Sub

Public Sub OnFullAudit(control As Object)
    On Error GoTo E
    MAudit.RunFullAudit
    Dim results As Collection: Set results = MAudit.GetResults()
    Dim summary As String: summary = MAudit.GetSummary()
    Dim txt As String
    txt = "FULL AUDIT REPORT" & vbCrLf & summary & vbCrLf & String(36, "-") & vbCrLf
    If results.Count = 0 Then
        txt = txt & "No issues found."
    Else
        Dim r As Variant, lastCat As String
        For Each r In results
            If CStr(r(0)) <> lastCat Then txt = txt & vbCrLf & "[" & CStr(r(0)) & "]" & vbCrLf: lastCat = CStr(r(0))
            If CLng(r(1)) > 0 Then txt = txt & "  Slide " & CLng(r(1)) & ": " Else txt = txt & "  "
            txt = txt & CStr(r(2)) & vbCrLf
        Next r
    End If
    ShowResults txt, summary
    Exit Sub
E:  ShowResults "Error: " & Err.Description, "Error"
End Sub

' ============================================================
' TABLE
' ============================================================

Public Sub GetTableEnabled(control As Object, ByRef enabled As Variant)
    On Error Resume Next
    Dim shp As Shape: Set shp = MCore.GetSelectedShape()
    enabled = False
    If Not shp Is Nothing Then enabled = MCore.IsTable(shp)
    On Error GoTo 0
End Sub

Public Sub GetTableInfoLabel(control As Object, ByRef label As Variant)
    On Error Resume Next
    label = MTable.GetTableInfo()
    If Len(label & "") = 0 Then label = " "
    On Error GoTo 0
End Sub

Public Sub OnEqRows(control As Object):  MTable.EqualizeRows:    RefreshAll: End Sub
Public Sub OnEqCols(control As Object):  MTable.EqualizeColumns: RefreshAll: End Sub

Public Sub OnBorder(control As Object)
    On Error GoTo E
    Select Case control.Tag
        Case "none":  MTable.RemoveBorders
        Case "outer": MTable.OuterBorderOnly 1
        Case "all":   MTable.SetBorderWeight 1
    End Select
    RefreshAll
    Exit Sub
E:  MsgBox "Border error: " & Err.Description, vbExclamation
End Sub

Public Sub OnWeight(control As Object)
    On Error GoTo E
    MTable.SetBorderWeight CSng(control.Tag)
    RefreshAll
    Exit Sub
E:  MsgBox "Weight error: " & Err.Description, vbExclamation
End Sub

Public Sub OnDarkHdr(control As Object)
    On Error GoTo E
    MTable.StyleHeaderRow "#1E3A5F", "#FFFFFF"
    RefreshAll
    Exit Sub
E:  MsgBox "Header error: " & Err.Description, vbExclamation
End Sub

Public Sub OnExplodeTable(control As Object)
    On Error GoTo E
    MTable.ExplodeTable
    RefreshAll
    Exit Sub
E:  MsgBox "Explode error: " & Err.Description, vbExclamation
End Sub

Public Sub OnImplodeTable(control As Object)
    On Error GoTo E
    MTable.ImplodeToTable
    RefreshAll
    Exit Sub
E:  MsgBox "Implode error: " & Err.Description, vbExclamation
End Sub

' ============================================================
' SLIDE
' ============================================================

Public Sub OnCopyLayout(control As Object):  MSlide.CopyLayout:  RefreshAll: End Sub
Public Sub OnClearLayout(control As Object): MSlide.ClearCapture: RefreshAll: End Sub

Public Sub GetCaptureLabel(control As Object, ByRef label As Variant)
    label = MSlide.GetCaptureInfo()
    If Len(label & "") = 0 Then label = " "
End Sub

Public Sub GetCaptureEnabled(control As Object, ByRef enabled As Variant)
    enabled = MSlide.HasCapture()
End Sub

Public Sub OnApplyThis(control As Object)
    On Error GoTo E
    Dim n As Long: n = MSlide.ApplyToCurrentSlide()
    MsgBox n & " shape(s) matched.", vbInformation, "Apply Layout"
    RefreshAll
    Exit Sub
E:  MsgBox "Apply error: " & Err.Description, vbExclamation
End Sub

Public Sub OnApplyAll(control As Object)
    On Error GoTo E
    If MsgBox("Apply layout to ALL slides?", vbYesNo + vbQuestion) = vbNo Then Exit Sub
    Dim n As Long: n = MSlide.ApplyToAllSlides()
    MsgBox n & " shape(s) matched across slides.", vbInformation, "Apply Layout"
    RefreshAll
    Exit Sub
E:  MsgBox "Apply error: " & Err.Description, vbExclamation
End Sub

Public Sub OnSyncTitles(control As Object)
    Dim n As Long: n = MSlide.SyncTitles()
    MsgBox "Titles synced to " & n & " slide(s).", vbInformation, "Sync"
    RefreshAll
End Sub

Public Sub OnSyncBodies(control As Object)
    Dim n As Long: n = MSlide.SyncBodies()
    MsgBox "Bodies synced to " & n & " slide(s).", vbInformation, "Sync"
    RefreshAll
End Sub

Public Sub OnSyncPageNum(control As Object)
    Dim n As Long: n = MSlide.SyncPageNumbers()
    MsgBox "Page # synced to " & n & " slide(s).", vbInformation, "Sync"
    RefreshAll
End Sub

Public Sub OnSyncFooters(control As Object)
    Dim n As Long: n = MSlide.SyncFooters()
    MsgBox "Footers synced to " & n & " slide(s).", vbInformation, "Sync"
    RefreshAll
End Sub

Public Sub OnSyncMasters(control As Object)
    On Error GoTo E
    If MsgBox("Push positions to ALL masters?", vbYesNo + vbQuestion) = vbNo Then Exit Sub
    Dim n As Long: n = MSlide.SyncToMasters()
    MsgBox "Updated " & n & " placeholder(s) across masters.", vbInformation, "Sync Masters"
    Exit Sub
E:  MsgBox "Sync masters error: " & Err.Description, vbExclamation
End Sub

Public Sub OnEnforceFooters(control As Object)
    On Error GoTo E
    Dim n As Long: n = MSlide.EnforceFooters()
    MsgBox "Footer/page# enforced on " & n & " placeholder(s).", vbInformation, "Enforce Footers"
    RefreshAll
    Exit Sub
E:  MsgBox "Enforce footers error: " & Err.Description, vbExclamation
End Sub

Public Sub OnGenAgenda(control As Object)
    On Error GoTo E
    MAgenda.GenerateAgenda
    RefreshAll
    Exit Sub
E:  MsgBox "Agenda error: " & Err.Description, vbExclamation
End Sub

Public Sub OnRefAgenda(control As Object)
    On Error GoTo E
    MAgenda.RefreshAgenda
    RefreshAll
    Exit Sub
E:  MsgBox "Agenda refresh error: " & Err.Description, vbExclamation
End Sub

' ============================================================
' PICTURE
' ============================================================

Public Sub OnResetPicture(control As Object)
    On Error GoTo E
    MPicture.ResetPicture
    RefreshAll
    Exit Sub
E:  MsgBox "Reset picture error: " & Err.Description, vbExclamation
End Sub

Public Sub OnResetAspect(control As Object)
    On Error GoTo E
    MPicture.ResetAspectRatio
    RefreshAll
    Exit Sub
E:  MsgBox "Reset aspect error: " & Err.Description, vbExclamation
End Sub

Public Sub OnFitPicture(control As Object)
    On Error GoTo E
    MPicture.FitToShape
    RefreshAll
    Exit Sub
E:  MsgBox "Fit picture error: " & Err.Description, vbExclamation
End Sub

Public Sub OnCompressPics(control As Object)
    On Error GoTo E
    MPicture.CompressPictures
    Exit Sub
E:  MsgBox "Compress error: " & Err.Description, vbExclamation
End Sub

' ============================================================
' STYLES
' ============================================================

Public Sub OnStyleText(control As Object)
    On Error GoTo E
    Dim shp As Shape: Set shp = MCore.GetSelectedShape()
    If shp Is Nothing Then MsgBox "Select a shape first.", vbInformation: Exit Sub
    MStyles.ApplyTextStyle shp, control.Tag
    RefreshAll
    Exit Sub
E:  MsgBox "Text style error: " & Err.Description, vbExclamation
End Sub

Public Sub OnStyleShape(control As Object)
    On Error GoTo E
    Dim shp As Shape: Set shp = MCore.GetSelectedShape()
    If shp Is Nothing Then MsgBox "Select a shape first.", vbInformation: Exit Sub
    MStyles.ApplyShapeStyle shp, control.Tag
    RefreshAll
    Exit Sub
E:  MsgBox "Shape style error: " & Err.Description, vbExclamation
End Sub

Public Sub OnStylePara(control As Object)
    On Error GoTo E
    Dim shp As Shape: Set shp = MCore.GetSelectedShape()
    If shp Is Nothing Then MsgBox "Select a shape first.", vbInformation: Exit Sub
    MStyles.ApplyParagraphStyle shp, control.Tag
    RefreshAll
    Exit Sub
E:  MsgBox "Para style error: " & Err.Description, vbExclamation
End Sub

Public Sub OnManageStyles(control As Object)
    On Error GoTo E
    UFStyles.Show vbModal
    Exit Sub
E:  MsgBox "Style manager error: " & Err.Description, vbExclamation
End Sub

Public Sub OnCaptureTableStyle(control As Object)
    On Error GoTo E
    Dim shp As Shape: Set shp = MCore.GetSelectedShape()
    If shp Is Nothing Then MsgBox "Select a table first.", vbInformation: Exit Sub
    If Not MCore.IsTable(shp) Then MsgBox "Selected shape is not a table.", vbInformation: Exit Sub

    Dim raw As String: raw = MStyles.CaptureTableStyle(shp)
    If Len(raw) = 0 Then MsgBox "Could not read table formatting.", vbExclamation: Exit Sub

    Dim styleName As String
    styleName = InputBox("Name for this table style:", "Capture Table Style", "")
    If Len(Trim(styleName)) = 0 Then Exit Sub
    styleName = Trim(styleName)

    MStyles.SaveStyle "TBL", styleName, raw
    MsgBox "Table style '" & styleName & "' captured.", vbInformation, "Capture Table Style"
    Exit Sub
E:  MsgBox "Capture table style error: " & Err.Description, vbExclamation
End Sub

Public Sub OnApplyTableStyle(control As Object)
    On Error GoTo E
    Dim shp As Shape: Set shp = MCore.GetSelectedShape()
    If shp Is Nothing Then MsgBox "Select a table first.", vbInformation: Exit Sub
    If Not MCore.IsTable(shp) Then MsgBox "Selected shape is not a table.", vbInformation: Exit Sub

    Dim styles As Collection: Set styles = MStyles.ListStyles("TBL")
    If styles.Count = 0 Then
        MsgBox "No table styles saved. Use 'Capture Style' first.", vbInformation
        Exit Sub
    End If

    ' Build list for InputBox
    Dim lst As String: lst = ""
    Dim s As Variant
    For Each s In styles
        lst = lst & "  " & CStr(s(0)) & vbCrLf
    Next s

    Dim choice As String
    choice = InputBox("Enter table style name:" & vbCrLf & vbCrLf & _
        "Available styles:" & vbCrLf & lst, "Apply Table Style", CStr(styles(1)(0)))
    If Len(Trim(choice)) = 0 Then Exit Sub

    Dim states As New Collection
    states.Add MCore.CaptureShapeState(shp)
    MStyles.ApplyTableStyle shp, Trim(choice)
    MCore.PushUndo "style-tbl", "Apply table style: " & Trim(choice), states
    RefreshAll
    Exit Sub
E:  MsgBox "Apply table style error: " & Err.Description, vbExclamation
End Sub

' ============================================================
' MASTER
' ============================================================

Public Sub OnListMasters(control As Object)
    ShowResults MMaster.GetMasterSummary(), "Master summary"
End Sub

Public Sub OnDelUnused(control As Object)
    On Error GoTo E
    If MsgBox("Delete unused masters?", vbYesNo + vbQuestion) = vbNo Then Exit Sub
    Dim n As Long: n = MMaster.DeleteUnusedMasters()
    ShowResults MMaster.GetMasterSummary(), n & " deleted"
    Exit Sub
E:  ShowResults "Error: " & Err.Description, "Error"
End Sub

Public Sub OnConsolidate(control As Object)
    On Error GoTo E
    If MsgBox("Move all slides to first master?", vbYesNo + vbQuestion) = vbNo Then Exit Sub
    Dim n As Long: n = MMaster.ConsolidateToFirstMaster()
    ShowResults MMaster.GetMasterSummary(), n & " moved"
    Exit Sub
E:  ShowResults "Error: " & Err.Description, "Error"
End Sub

Public Sub OnSyncFont(control As Object)
    On Error GoTo E
    If MsgBox("Push fonts to all masters?", vbYesNo + vbQuestion) = vbNo Then Exit Sub
    Dim n As Long: n = MMaster.SyncFontToMasters()
    MsgBox "Font synced to " & n & " placeholder(s).", vbInformation, "Sync Fonts"
    Exit Sub
E:  MsgBox "Sync font error: " & Err.Description, vbExclamation
End Sub

' ============================================================
' UNDO / REDO
' ============================================================

Public Sub OnUndo(control As Object): MCore.PopUndo:  RefreshAll: End Sub
Public Sub OnRedo(control As Object): MCore.PopRedo:  RefreshAll: End Sub
Public Sub GetUndoEnabled(control As Object, ByRef enabled As Variant): enabled = MCore.HasUndo(): End Sub
Public Sub GetRedoEnabled(control As Object, ByRef enabled As Variant): enabled = MCore.HasRedo(): End Sub

' ============================================================
' RESULTS PANEL — show/hide UFResults
' ============================================================

Public Sub OnToggleResults(control As Object)
    On Error Resume Next
    If IsResultsLoaded() Then
        UFResults.Hide
    Else
        UFResults.Show vbModeless
    End If
    On Error GoTo 0
End Sub

Private Sub ShowResults(ByVal txt As String, ByVal status As String)
    On Error Resume Next
    UFResults.Show vbModeless
    UFResults.SetResults txt, status
    On Error GoTo 0
End Sub

Private Function IsResultsLoaded() As Boolean
    Dim frm As Object
    For Each frm In VBA.UserForms
        If frm.Name = "UFResults" Then IsResultsLoaded = True: Exit Function
    Next
    IsResultsLoaded = False
End Function

' ============================================================
' TEXT — Case & Font
' ============================================================

Public Sub OnCaseUpper(control As Object):     MText.CaseUpper:     RefreshAll: End Sub
Public Sub OnCaseLower(control As Object):     MText.CaseLower:     RefreshAll: End Sub
Public Sub OnCaseTitleCase(control As Object): MText.CaseTitleCase: RefreshAll: End Sub
Public Sub OnCaseSentence(control As Object):  MText.CaseSentence:  RefreshAll: End Sub

Public Sub OnFindReplaceFont(control As Object)
    On Error GoTo E
    Dim n As Long: n = MText.FindReplaceFont()
    If n > 0 Then MsgBox n & " font run(s) replaced.", vbInformation, "Find & Replace Font"
    RefreshAll
    Exit Sub
E:  MsgBox "Find/Replace font error: " & Err.Description, vbExclamation
End Sub

' ============================================================
' LAYOUT — Transform (Rotate / Flip / Replace Shape)
' ============================================================

Public Sub OnRotate90CW(control As Object):      MShape.Rotate90CW:       RefreshAll: End Sub
Public Sub OnRotate90CCW(control As Object):     MShape.Rotate90CCW:      RefreshAll: End Sub
Public Sub OnResetRotation(control As Object):   MShape.ResetRotation:    RefreshAll: End Sub
Public Sub OnFlipH(control As Object):           MShape.FlipH:            RefreshAll: End Sub
Public Sub OnFlipV(control As Object):           MShape.FlipV:            RefreshAll: End Sub
Public Sub OnReplaceShapeType(control As Object): MShape.ReplaceShapeType: RefreshAll: End Sub

' ============================================================
' AUDIT — Replace Color & Accessibility
' ============================================================

Public Sub OnReplaceColor(control As Object)
    On Error GoTo E
    Dim n As Long: n = MColors.ReplaceColor()
    If n > 0 Then
        ShowResults n & " color instance(s) replaced.", n & " replaced"
    End If
    RefreshAll
    Exit Sub
E:  ShowResults "Error: " & Err.Description, "Error"
End Sub

Public Sub OnCheckAccessibility(control As Object)
    On Error GoTo E
    Dim result As Variant: result = MAudit.CheckAccessibility()
    ShowResults CStr(result(0)), CStr(result(1)) & " issue(s)"
    Exit Sub
E:  ShowResults "Error: " & Err.Description, "Error"
End Sub

' ============================================================
' SLIDE — Clean (Notes / Hidden Slides / Metadata)
' ============================================================

Public Sub OnClearNotes(control As Object)
    On Error GoTo E
    If MsgBox("Clear speaker notes from ALL slides?", vbYesNo + vbQuestion, "Clear Notes") = vbNo Then Exit Sub
    Dim n As Long: n = MClean.ClearAllNotes()
    MsgBox "Notes cleared from " & n & " slide(s).", vbInformation, "Clear Notes"
    Exit Sub
E:  MsgBox "Clear notes error: " & Err.Description, vbExclamation
End Sub

Public Sub OnHiddenSlides(control As Object)
    On Error GoTo E
    Dim report As String: report = MClean.GetHiddenSlideReport()
    ShowResults report, "Hidden slides"
    Exit Sub
E:  ShowResults "Error: " & Err.Description, "Error"
End Sub

Public Sub OnUnhideAll(control As Object)
    On Error GoTo E
    Dim n As Long: n = MClean.UnhideAllSlides()
    MsgBox n & " slide(s) unhidden.", vbInformation, "Unhide Slides"
    RefreshAll
    Exit Sub
E:  MsgBox "Unhide error: " & Err.Description, vbExclamation
End Sub

Public Sub OnRemoveMetadata(control As Object)
    On Error GoTo E
    If MsgBox("Remove personal metadata (author, company) and all comments?", _
        vbYesNo + vbQuestion, "Remove Metadata") = vbNo Then Exit Sub
    MClean.RemoveMetadata
    Exit Sub
E:  MsgBox "Remove metadata error: " & Err.Description, vbExclamation
End Sub
