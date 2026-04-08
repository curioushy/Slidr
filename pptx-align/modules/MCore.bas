Attribute VB_Name = "MCore"
Option Explicit

' ============================================================
' MCore.bas — Core Utilities + Undo Engine
' ============================================================

' --- Windows Color Picker API ---
Private Type CHOOSECOLOR_TYPE
    lStructSize As Long
    hwndOwner As LongPtr
    hInstance As LongPtr
    rgbResult As Long
    lpCustColors As LongPtr
    flags As Long
    lCustData As LongPtr
    lpfnHook As LongPtr
    lpTemplateName As LongPtr
End Type

Private Declare PtrSafe Function ChooseColorAPI Lib "comdlg32.dll" _
    Alias "ChooseColorA" (pCC As CHOOSECOLOR_TYPE) As Long

Private mCustColors(0 To 15) As Long

Private mUndoStack As Collection
Private mRedoStack As Collection
Private Const MAX_HISTORY As Long = 10

' ============================================================
' Unit Conversion
' ============================================================

Public Function PtToEmu(ByVal pts As Single) As Long
    ' 1 point = 12700 EMUs (English Metric Units, used in OOXML)
    PtToEmu = CLng(pts * 12700)
End Function

Public Function EmuToPt(ByVal emu As Long) As Single
    EmuToPt = emu / 12700
End Function

Public Function PtToCm(ByVal pts As Single) As Single
    ' 1 inch = 72 points = 2.54 cm
    PtToCm = pts * 2.54 / 72
End Function

Public Function CmToPt(ByVal cm As Single) As Single
    CmToPt = cm * 72 / 2.54
End Function

Public Function PtToInches(ByVal pts As Single) As Single
    PtToInches = pts / 72
End Function

Public Function InchesToPt(ByVal inches As Single) As Single
    InchesToPt = inches * 72
End Function

' ============================================================
' Color Conversion
' ============================================================

Public Function RGBToHex(ByVal r As Long, ByVal g As Long, ByVal b As Long) As String
    ' Pads each channel to 2 hex digits
    RGBToHex = "#" & Right("0" & Hex(r), 2) & Right("0" & Hex(g), 2) & Right("0" & Hex(b), 2)
End Function

Public Sub HexToRGB(ByVal hexStr As String, ByRef r As Long, ByRef g As Long, ByRef b As Long)
    If Left(hexStr, 1) = "#" Then hexStr = Mid(hexStr, 2)
    r = CLng("&H" & Left(hexStr, 2))
    g = CLng("&H" & Mid(hexStr, 3, 2))
    b = CLng("&H" & Right(hexStr, 2))
End Sub

Public Function ShowColorPicker(Optional ByVal initialRGB As Long = 0) As Long
    ' Opens the Windows color picker dialog.
    ' Returns selected RGB Long, or -1 if user cancelled.
    Dim cc As CHOOSECOLOR_TYPE
    cc.lStructSize = LenB(cc)
    cc.hwndOwner = 0
    cc.rgbResult = initialRGB
    cc.lpCustColors = VarPtr(mCustColors(0))
    cc.flags = &H1 Or &H2   ' CC_RGBINIT | CC_FULLOPEN
    If ChooseColorAPI(cc) <> 0 Then
        ShowColorPicker = cc.rgbResult
    Else
        ShowColorPicker = -1
    End If
End Function

Public Function LongToHex(ByVal rgbLong As Long) As String
    LongToHex = RGBToHex(rgbLong And &HFF, (rgbLong \ &H100) And &HFF, (rgbLong \ &H10000) And &HFF)
End Function

Public Function ColorDistance(ByVal c1 As Long, ByVal c2 As Long) As Long
    ' Sum of absolute channel differences. Used by color audit to detect near-miss outliers.
    ' PowerPoint's .RGB Long: R in low byte, G in second byte, B in third byte (same as VBA RGB()).
    Dim r1 As Long, g1 As Long, b1 As Long
    Dim r2 As Long, g2 As Long, b2 As Long
    r1 = c1 And &HFF
    g1 = (c1 \ &H100) And &HFF
    b1 = (c1 \ &H10000) And &HFF
    r2 = c2 And &HFF
    g2 = (c2 \ &H100) And &HFF
    b2 = (c2 \ &H10000) And &HFF
    ColorDistance = Abs(r1 - r2) + Abs(g1 - g2) + Abs(b1 - b2)
End Function

' ============================================================
' Shape Utilities
' ============================================================

Public Function GetShapeBounds(ByVal shp As Shape) As Variant
    ' Returns Array(Left, Top, Right, Bottom) in points
    GetShapeBounds = Array(shp.Left, shp.Top, shp.Left + shp.Width, shp.Top + shp.Height)
End Function

Public Function GetSelectedShape() As Shape
    ' Returns the single selected shape, or Nothing if not exactly one shape selected.
    Set GetSelectedShape = Nothing
    On Error Resume Next
    Dim sel As Selection
    Set sel = ActiveWindow.Selection
    If sel Is Nothing Then Exit Function
    If sel.Type <> ppSelectionShapes Then Exit Function
    If sel.ShapeRange.Count <> 1 Then Exit Function
    Set GetSelectedShape = sel.ShapeRange(1)
    On Error GoTo 0
End Function

Public Function GetSelectedShapes() As Collection
    ' Returns all selected shapes as a Collection. Empty collection if no shapes selected.
    Dim result As New Collection
    Set GetSelectedShapes = result
    On Error Resume Next
    Dim sel As Selection
    Set sel = ActiveWindow.Selection
    If sel Is Nothing Then Exit Function
    If sel.Type <> ppSelectionShapes Then Exit Function
    Dim i As Long
    For i = 1 To sel.ShapeRange.Count
        result.Add sel.ShapeRange(i)
    Next i
    On Error GoTo 0
End Function

Public Function IsTable(ByVal shp As Shape) As Boolean
    ' Safe HasTable check — some shape types (charts, media) throw on .HasTable
    On Error Resume Next
    IsTable = shp.HasTable
    If Err.Number <> 0 Then IsTable = False
    On Error GoTo 0
End Function

' ============================================================
' Undo Engine
' ============================================================
'
' Each undo entry is an Array(operationType, description, shapeStates):
'   operationType: String — "snap", "align", "style-txt", "style-shp", "style-par", "color-fix"
'   description:   String — human-readable, e.g. "Snap move -> Table1.Col3.Right"
'   shapeStates:   Collection of ShapeState arrays
'
' ShapeState array: Array(slideIndex, shapeID, left, top, width, height, extraData)
'   slideIndex: Long  — 1-based index into ActivePresentation.Slides
'   shapeID:    Long  — Shape.Id (unique within a slide, stable until the shape is deleted)
'   left/top/width/height: Single — geometry in points
'   extraData:  Variant — Empty for snap/align; populated for style/color ops (Phase 5+)

Private Sub EnsureStacks()
    If mUndoStack Is Nothing Then Set mUndoStack = New Collection
    If mRedoStack Is Nothing Then Set mRedoStack = New Collection
End Sub

Public Function CaptureShapeState(ByVal shp As Shape) As Variant
    ' Capture shape geometry before modification so it can be restored.
    CaptureShapeState = Array(shp.Parent.SlideIndex, shp.Id, _
        shp.Left, shp.Top, shp.Width, shp.Height, Empty)
End Function

Public Function CaptureShapeStateWithExtra(ByVal shp As Shape, ByVal extra As Variant) As Variant
    ' Same as CaptureShapeState but carries operation-specific data for style/color undo.
    CaptureShapeStateWithExtra = Array(shp.Parent.SlideIndex, shp.Id, _
        shp.Left, shp.Top, shp.Width, shp.Height, extra)
End Function

Public Sub PushUndo(ByVal operationType As String, ByVal description As String, _
    ByVal shapeStates As Collection)
    EnsureStacks
    ' New action clears redo — standard undo/redo behavior
    Set mRedoStack = New Collection
    ' Drop oldest entry if at capacity
    Do While mUndoStack.Count >= MAX_HISTORY
        mUndoStack.Remove 1
    Loop
    mUndoStack.Add Array(operationType, description, shapeStates)
End Sub

Public Sub PopUndo()
    ' Undo: restore previous state, capture current state for redo
    EnsureStacks
    If mUndoStack.Count = 0 Then Exit Sub

    Dim entry As Variant
    entry = mUndoStack(mUndoStack.Count)
    mUndoStack.Remove mUndoStack.Count

    Dim states As Collection
    Set states = entry(2)

    ' Capture current state of affected shapes BEFORE restoring (for redo)
    Dim redoStates As New Collection
    Dim state As Variant
    Dim sld As Slide
    Dim shp As Shape
    Dim i As Long

    For Each state In states
        On Error Resume Next
        Set sld = ActivePresentation.Slides(CLng(state(0)))
        If Err.Number <> 0 Then Err.Clear: GoTo UndoNext
        On Error GoTo 0

        Set shp = Nothing
        For i = 1 To sld.Shapes.Count
            On Error Resume Next
            If sld.Shapes(i).Id = CLng(state(1)) Then Set shp = sld.Shapes(i)
            On Error GoTo 0
            If Not shp Is Nothing Then Exit For
        Next i
        If shp Is Nothing Then GoTo UndoNext

        ' Snapshot current geometry for redo
        redoStates.Add CaptureShapeState(shp)

        ' Restore previous geometry
        On Error Resume Next
        shp.Left = state(2)
        shp.Top = state(3)
        shp.Width = state(4)
        shp.Height = state(5)
        On Error GoTo 0

UndoNext:
    Next state

    ' Push redo entry (same operation type/description, but with current-state snapshots)
    Do While mRedoStack.Count >= MAX_HISTORY
        mRedoStack.Remove 1
    Loop
    mRedoStack.Add Array(entry(0), entry(1), redoStates)
End Sub

Public Sub PopRedo()
    ' Redo: restore the state that was captured when we undid
    EnsureStacks
    If mRedoStack.Count = 0 Then Exit Sub

    Dim entry As Variant
    entry = mRedoStack(mRedoStack.Count)
    mRedoStack.Remove mRedoStack.Count

    Dim states As Collection
    Set states = entry(2)

    ' Capture current state for undo before applying redo
    Dim undoStates As New Collection
    Dim state As Variant
    Dim sld As Slide
    Dim shp As Shape
    Dim i As Long

    For Each state In states
        On Error Resume Next
        Set sld = ActivePresentation.Slides(CLng(state(0)))
        If Err.Number <> 0 Then Err.Clear: GoTo RedoNext
        On Error GoTo 0

        Set shp = Nothing
        For i = 1 To sld.Shapes.Count
            On Error Resume Next
            If sld.Shapes(i).Id = CLng(state(1)) Then Set shp = sld.Shapes(i)
            On Error GoTo 0
            If Not shp Is Nothing Then Exit For
        Next i
        If shp Is Nothing Then GoTo RedoNext

        undoStates.Add CaptureShapeState(shp)

        On Error Resume Next
        shp.Left = state(2)
        shp.Top = state(3)
        shp.Width = state(4)
        shp.Height = state(5)
        On Error GoTo 0

RedoNext:
    Next state

    ' Push back onto undo stack (without clearing redo — we're inside a redo operation)
    Do While mUndoStack.Count >= MAX_HISTORY
        mUndoStack.Remove 1
    Loop
    mUndoStack.Add Array(entry(0), entry(1), undoStates)
End Sub

Public Function GetUndoDescription() As String
    EnsureStacks
    If mUndoStack.Count = 0 Then
        GetUndoDescription = ""
    Else
        Dim entry As Variant
        entry = mUndoStack(mUndoStack.Count)
        GetUndoDescription = entry(1)
    End If
End Function

Public Function GetRedoDescription() As String
    EnsureStacks
    If mRedoStack.Count = 0 Then
        GetRedoDescription = ""
    Else
        Dim entry As Variant
        entry = mRedoStack(mRedoStack.Count)
        GetRedoDescription = entry(1)
    End If
End Function

Public Function HasUndo() As Boolean
    EnsureStacks
    HasUndo = (mUndoStack.Count > 0)
End Function

Public Function HasRedo() As Boolean
    EnsureStacks
    HasRedo = (mRedoStack.Count > 0)
End Function
