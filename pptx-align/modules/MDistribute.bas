Attribute VB_Name = "MDistribute"
Option Explicit

' ============================================================
' MDistribute.bas  —  Power Layout Tools
' ============================================================
' Distribute, swap, center, remove gaps, grid arrange,
' select similar, same gap, same size.

' ============================================================
' Distribute Horizontal
' ============================================================

Public Sub DistributeHorizontal()
    On Error GoTo Err1
    Dim shapes As Collection: Set shapes = MCore.GetSelectedShapes()
    If shapes.Count < 3 Then MsgBox "Select 3 or more shapes to distribute.", vbInformation: Exit Sub

    Dim states As New Collection
    Dim shp As Shape
    For Each shp In shapes: states.Add MCore.CaptureShapeState(shp): Next shp

    Dim arr() As Shape: ReDim arr(1 To shapes.Count)
    Dim i As Long
    For i = 1 To shapes.Count: Set arr(i) = shapes(i): Next i
    SortByLeft arr

    Dim totalShapeW As Single: totalShapeW = 0
    For i = 1 To UBound(arr): totalShapeW = totalShapeW + arr(i).Width: Next i
    Dim spanLeft As Single: spanLeft = arr(1).Left
    Dim spanRight As Single: spanRight = arr(UBound(arr)).Left + arr(UBound(arr)).Width
    Dim gap As Single: gap = (spanRight - spanLeft - totalShapeW) / (UBound(arr) - 1)

    Dim x As Single: x = spanLeft
    For i = 1 To UBound(arr)
        arr(i).Left = x: x = x + arr(i).Width + gap
    Next i

    MCore.PushUndo "distribute", "Distribute H (" & shapes.Count & ")", states
    Exit Sub
Err1: MsgBox "Distribute H error: " & Err.Description, vbExclamation
End Sub

' ============================================================
' Distribute Vertical
' ============================================================

Public Sub DistributeVertical()
    On Error GoTo Err1
    Dim shapes As Collection: Set shapes = MCore.GetSelectedShapes()
    If shapes.Count < 3 Then MsgBox "Select 3 or more shapes to distribute.", vbInformation: Exit Sub

    Dim states As New Collection
    Dim shp As Shape
    For Each shp In shapes: states.Add MCore.CaptureShapeState(shp): Next shp

    Dim arr() As Shape: ReDim arr(1 To shapes.Count)
    Dim i As Long
    For i = 1 To shapes.Count: Set arr(i) = shapes(i): Next i
    SortByTop arr

    Dim totalShapeH As Single: totalShapeH = 0
    For i = 1 To UBound(arr): totalShapeH = totalShapeH + arr(i).Height: Next i
    Dim spanTop As Single: spanTop = arr(1).Top
    Dim spanBot As Single: spanBot = arr(UBound(arr)).Top + arr(UBound(arr)).Height
    Dim gap As Single: gap = (spanBot - spanTop - totalShapeH) / (UBound(arr) - 1)

    Dim curY As Single: curY = spanTop
    For i = 1 To UBound(arr)
        arr(i).Top = curY: curY = curY + arr(i).Height + gap
    Next i

    MCore.PushUndo "distribute", "Distribute V (" & shapes.Count & ")", states
    Exit Sub
Err1: MsgBox "Distribute V error: " & Err.Description, vbExclamation
End Sub

' ============================================================
' Swap Positions (exactly 2 shapes)
' ============================================================

Public Sub SwapPositions()
    On Error GoTo Err1
    Dim shapes As Collection: Set shapes = MCore.GetSelectedShapes()
    If shapes.Count <> 2 Then MsgBox "Select exactly 2 shapes to swap.", vbInformation: Exit Sub

    Dim states As New Collection
    states.Add MCore.CaptureShapeState(shapes(1))
    states.Add MCore.CaptureShapeState(shapes(2))

    Dim aL As Single: aL = shapes(1).Left
    Dim aT As Single: aT = shapes(1).Top
    shapes(1).Left = shapes(2).Left: shapes(1).Top = shapes(2).Top
    shapes(2).Left = aL: shapes(2).Top = aT

    MCore.PushUndo "swap", "Swap 2 shapes", states
    Exit Sub
Err1: MsgBox "Swap error: " & Err.Description, vbExclamation
End Sub

' ============================================================
' Center on Slide
' ============================================================

Public Sub CenterOnSlideH(): CenterOnSlide True, False: End Sub
Public Sub CenterOnSlideV(): CenterOnSlide False, True: End Sub
Public Sub CenterOnSlideBoth(): CenterOnSlide True, True: End Sub

Private Sub CenterOnSlide(ByVal doH As Boolean, ByVal doV As Boolean)
    On Error GoTo Err1
    Dim shapes As Collection: Set shapes = MCore.GetSelectedShapes()
    If shapes.Count = 0 Then MsgBox "Select one or more shapes.", vbInformation: Exit Sub

    Dim states As New Collection
    Dim shp As Shape
    For Each shp In shapes: states.Add MCore.CaptureShapeState(shp): Next shp

    Dim slideW As Single: slideW = ActivePresentation.PageSetup.SlideWidth
    Dim slideH As Single: slideH = ActivePresentation.PageSetup.SlideHeight
    For Each shp In shapes
        If doH Then shp.Left = (slideW - shp.Width) / 2
        If doV Then shp.Top = (slideH - shp.Height) / 2
    Next shp

    Dim desc As String
    If doH And doV Then desc = "Center both" Else: If doH Then desc = "Center H" Else desc = "Center V"
    MCore.PushUndo "center", desc & " (" & shapes.Count & ")", states
    Exit Sub
Err1: MsgBox "Center error: " & Err.Description, vbExclamation
End Sub

' ============================================================
' Make Same Size (match all to first selected)
' ============================================================

Public Sub MakeSameWidth(): MakeSameSize True, False: End Sub
Public Sub MakeSameHeight(): MakeSameSize False, True: End Sub
Public Sub MakeSameBoth(): MakeSameSize True, True: End Sub

Private Sub MakeSameSize(ByVal doW As Boolean, ByVal doH As Boolean)
    On Error GoTo Err1
    Dim shapes As Collection: Set shapes = MCore.GetSelectedShapes()
    If shapes.Count < 2 Then MsgBox "Select 2 or more shapes.", vbInformation: Exit Sub

    Dim states As New Collection
    Dim shp As Shape
    For Each shp In shapes: states.Add MCore.CaptureShapeState(shp): Next shp

    Dim refW As Single: refW = shapes(1).Width
    Dim refH As Single: refH = shapes(1).Height
    Dim i As Long
    For i = 2 To shapes.Count
        If doW Then shapes(i).Width = refW
        If doH Then shapes(i).Height = refH
    Next i

    Dim desc As String
    If doW And doH Then desc = "Same size" Else: If doW Then desc = "Same width" Else desc = "Same height"
    MCore.PushUndo "same-size", desc & " (" & shapes.Count & ")", states
    Exit Sub
Err1: MsgBox "Same size error: " & Err.Description, vbExclamation
End Sub

' ============================================================
' Remove Gaps H (stack shapes edge-to-edge, left to right)
' ============================================================

Public Sub RemoveGapsH()
    On Error GoTo Err1
    Dim shapes As Collection: Set shapes = MCore.GetSelectedShapes()
    If shapes.Count < 2 Then MsgBox "Select 2 or more shapes.", vbInformation: Exit Sub

    Dim states As New Collection
    Dim shp As Shape
    For Each shp In shapes: states.Add MCore.CaptureShapeState(shp): Next shp

    Dim arr() As Shape: ReDim arr(1 To shapes.Count)
    Dim i As Long
    For i = 1 To shapes.Count: Set arr(i) = shapes(i): Next i
    SortByLeft arr

    Dim x As Single: x = arr(1).Left + arr(1).Width
    For i = 2 To UBound(arr)
        arr(i).Left = x: x = x + arr(i).Width
    Next i

    MCore.PushUndo "remove-gaps", "Remove gaps H (" & shapes.Count & ")", states
    Exit Sub
Err1: MsgBox "Remove gaps H error: " & Err.Description, vbExclamation
End Sub

' ============================================================
' Remove Gaps V (stack shapes edge-to-edge, top to bottom)
' ============================================================

Public Sub RemoveGapsV()
    On Error GoTo Err1
    Dim shapes As Collection: Set shapes = MCore.GetSelectedShapes()
    If shapes.Count < 2 Then MsgBox "Select 2 or more shapes.", vbInformation: Exit Sub

    Dim states As New Collection
    Dim shp As Shape
    For Each shp In shapes: states.Add MCore.CaptureShapeState(shp): Next shp

    Dim arr() As Shape: ReDim arr(1 To shapes.Count)
    Dim i As Long
    For i = 1 To shapes.Count: Set arr(i) = shapes(i): Next i
    SortByTop arr

    Dim curY As Single: curY = arr(1).Top + arr(1).Height
    For i = 2 To UBound(arr)
        arr(i).Top = curY: curY = curY + arr(i).Height
    Next i

    MCore.PushUndo "remove-gaps", "Remove gaps V (" & shapes.Count & ")", states
    Exit Sub
Err1: MsgBox "Remove gaps V error: " & Err.Description, vbExclamation
End Sub

' ============================================================
' Grid Arrange  —  arrange N shapes into R x C grid
' ============================================================
' Uses bounding box of all selected shapes as the grid area.
' Columns = user-specified (default 4 if not provided).
' Rows auto-calculated from shape count.
' Equal gaps between shapes; shapes resized to fit cells.

Public Sub ArrangeGrid(Optional ByVal cols As Long = 0)
    On Error GoTo Err1
    Dim shapes As Collection: Set shapes = MCore.GetSelectedShapes()
    If shapes.Count < 2 Then MsgBox "Select 2 or more shapes.", vbInformation: Exit Sub

    If cols <= 0 Then
        ' Auto-decide: square-ish layout
        cols = Int(Sqr(CDbl(shapes.Count)))
        If cols < 1 Then cols = 1
        If cols * cols < shapes.Count Then cols = cols + 1
    End If

    Dim rows As Long: rows = -Int(-CDbl(shapes.Count) / CDbl(cols))  ' ceiling

    Dim states As New Collection
    Dim shp As Shape
    For Each shp In shapes: states.Add MCore.CaptureShapeState(shp): Next shp

    ' Sort by reading order: top-to-bottom, left-to-right
    Dim arr() As Shape: ReDim arr(1 To shapes.Count)
    Dim i As Long
    For i = 1 To shapes.Count: Set arr(i) = shapes(i): Next i
    SortByTopLeft arr

    ' Compute bounding box of ALL selected shapes
    Dim bL As Single, bT As Single, bR As Single, bB As Single
    bL = arr(1).Left: bT = arr(1).Top
    bR = arr(1).Left + arr(1).Width: bB = arr(1).Top + arr(1).Height
    For i = 2 To UBound(arr)
        If arr(i).Left < bL Then bL = arr(i).Left
        If arr(i).Top < bT Then bT = arr(i).Top
        If arr(i).Left + arr(i).Width > bR Then bR = arr(i).Left + arr(i).Width
        If arr(i).Top + arr(i).Height > bB Then bB = arr(i).Top + arr(i).Height
    Next i

    Dim totalW As Single: totalW = bR - bL
    Dim totalH As Single: totalH = bB - bT
    Dim gapPx As Single: gapPx = 4   ' 4pt gap between cells

    Dim cellW As Single: cellW = (totalW - gapPx * (cols - 1)) / cols
    Dim cellH As Single: cellH = (totalH - gapPx * (rows - 1)) / rows
    If cellW < 5 Then cellW = 5
    If cellH < 5 Then cellH = 5

    Dim idx As Long: idx = 1
    Dim r As Long, c As Long
    For r = 0 To rows - 1
        For c = 0 To cols - 1
            If idx > UBound(arr) Then Exit For
            arr(idx).Left = bL + c * (cellW + gapPx)
            arr(idx).Top = bT + r * (cellH + gapPx)
            arr(idx).Width = cellW
            arr(idx).Height = cellH
            idx = idx + 1
        Next c
    Next r

    MCore.PushUndo "grid", "Grid " & rows & "x" & cols & " (" & shapes.Count & ")", states
    Exit Sub
Err1: MsgBox "Grid arrange error: " & Err.Description, vbExclamation
End Sub

' ============================================================
' Select Similar  — select all shapes matching a property
' ============================================================

Public Sub SelectSimilarFill()
    On Error GoTo Err1
    Dim shp As Shape: Set shp = MCore.GetSelectedShape()
    If shp Is Nothing Then MsgBox "Select a shape first.", vbInformation: Exit Sub

    Dim targetRGB As Long
    On Error Resume Next
    targetRGB = shp.Fill.ForeColor.RGB
    If Err.Number <> 0 Then MsgBox "Selected shape has no fill color.", vbInformation: Exit Sub
    On Error GoTo Err1

    Dim sld As Slide: Set sld = ActiveWindow.View.Slide
    Dim names() As String: ReDim names(1 To sld.Shapes.Count)
    Dim cnt As Long: cnt = 0

    Dim s As Shape
    For Each s In sld.Shapes
        On Error Resume Next
        If s.Fill.ForeColor.RGB = targetRGB Then
            cnt = cnt + 1: names(cnt) = s.Name
        End If
        Err.Clear
        On Error GoTo Err1
    Next s

    If cnt = 0 Then MsgBox "No matching shapes found.", vbInformation: Exit Sub
    ReDim Preserve names(1 To cnt)
    sld.Shapes.Range(names).Select
    Exit Sub
Err1: MsgBox "Select similar fill error: " & Err.Description, vbExclamation
End Sub

Public Sub SelectSimilarOutline()
    On Error GoTo Err1
    Dim shp As Shape: Set shp = MCore.GetSelectedShape()
    If shp Is Nothing Then MsgBox "Select a shape first.", vbInformation: Exit Sub

    Dim targetRGB As Long
    On Error Resume Next
    targetRGB = shp.Line.ForeColor.RGB
    If Err.Number <> 0 Then MsgBox "Selected shape has no outline.", vbInformation: Exit Sub
    On Error GoTo Err1

    Dim sld As Slide: Set sld = ActiveWindow.View.Slide
    Dim names() As String: ReDim names(1 To sld.Shapes.Count)
    Dim cnt As Long: cnt = 0

    Dim s As Shape
    For Each s In sld.Shapes
        On Error Resume Next
        If s.Line.ForeColor.RGB = targetRGB Then
            cnt = cnt + 1: names(cnt) = s.Name
        End If
        Err.Clear
        On Error GoTo Err1
    Next s

    If cnt = 0 Then MsgBox "No matching shapes found.", vbInformation: Exit Sub
    ReDim Preserve names(1 To cnt)
    sld.Shapes.Range(names).Select
    Exit Sub
Err1: MsgBox "Select similar outline error: " & Err.Description, vbExclamation
End Sub

Public Sub SelectSimilarFontSize()
    On Error GoTo Err1
    Dim shp As Shape: Set shp = MCore.GetSelectedShape()
    If shp Is Nothing Then MsgBox "Select a shape first.", vbInformation: Exit Sub

    Dim targetSize As Single
    On Error Resume Next
    If Not shp.HasTextFrame Then MsgBox "Shape has no text.", vbInformation: Exit Sub
    targetSize = shp.TextFrame.TextRange.Font.Size
    If Err.Number <> 0 Then MsgBox "Cannot read font size.", vbInformation: Exit Sub
    On Error GoTo Err1

    Dim sld As Slide: Set sld = ActiveWindow.View.Slide
    Dim names() As String: ReDim names(1 To sld.Shapes.Count)
    Dim cnt As Long: cnt = 0

    Dim s As Shape
    For Each s In sld.Shapes
        On Error Resume Next
        If s.HasTextFrame Then
            If s.TextFrame.HasText Then
                If Abs(s.TextFrame.TextRange.Font.Size - targetSize) < 0.1 Then
                    cnt = cnt + 1: names(cnt) = s.Name
                End If
            End If
        End If
        Err.Clear
        On Error GoTo Err1
    Next s

    If cnt = 0 Then MsgBox "No matching shapes found.", vbInformation: Exit Sub
    ReDim Preserve names(1 To cnt)
    sld.Shapes.Range(names).Select
    Exit Sub
Err1: MsgBox "Select similar font size error: " & Err.Description, vbExclamation
End Sub

Public Sub SelectSimilarFontName()
    On Error GoTo Err1
    Dim shp As Shape: Set shp = MCore.GetSelectedShape()
    If shp Is Nothing Then MsgBox "Select a shape first.", vbInformation: Exit Sub

    Dim targetFont As String
    On Error Resume Next
    If Not shp.HasTextFrame Then MsgBox "Shape has no text.", vbInformation: Exit Sub
    targetFont = shp.TextFrame.TextRange.Font.Name
    If Err.Number <> 0 Or Len(targetFont) = 0 Then MsgBox "Cannot read font.", vbInformation: Exit Sub
    On Error GoTo Err1

    Dim sld As Slide: Set sld = ActiveWindow.View.Slide
    Dim names() As String: ReDim names(1 To sld.Shapes.Count)
    Dim cnt As Long: cnt = 0

    Dim s As Shape
    For Each s In sld.Shapes
        On Error Resume Next
        If s.HasTextFrame Then
            If s.TextFrame.HasText Then
                If s.TextFrame.TextRange.Font.Name = targetFont Then
                    cnt = cnt + 1: names(cnt) = s.Name
                End If
            End If
        End If
        Err.Clear
        On Error GoTo Err1
    Next s

    If cnt = 0 Then MsgBox "No matching shapes found.", vbInformation: Exit Sub
    ReDim Preserve names(1 To cnt)
    sld.Shapes.Range(names).Select
    Exit Sub
Err1: MsgBox "Select similar font error: " & Err.Description, vbExclamation
End Sub

' ============================================================
' Scale Group — proportional scale around bounding box centre
' ============================================================

Public Sub ScaleGroupUp():   ScaleGroup 1.1: End Sub
Public Sub ScaleGroupDown(): ScaleGroup 0.9: End Sub

Public Sub ScaleGroup(ByVal factor As Single)
    On Error GoTo Err1
    Dim shapes As Collection: Set shapes = MCore.GetSelectedShapes()
    If shapes.Count = 0 Then MsgBox "Select one or more shapes.", vbInformation: Exit Sub

    Dim states As New Collection
    Dim shp As Shape
    For Each shp In shapes: states.Add MCore.CaptureShapeState(shp): Next shp

    ' Compute bounding box
    Dim bL As Single: bL = shapes(1).Left
    Dim bT As Single: bT = shapes(1).Top
    Dim bR As Single: bR = shapes(1).Left + shapes(1).Width
    Dim bB As Single: bB = shapes(1).Top + shapes(1).Height
    Dim i As Long
    For i = 2 To shapes.Count
        If shapes(i).Left < bL Then bL = shapes(i).Left
        If shapes(i).Top  < bT Then bT = shapes(i).Top
        If shapes(i).Left + shapes(i).Width  > bR Then bR = shapes(i).Left + shapes(i).Width
        If shapes(i).Top  + shapes(i).Height > bB Then bB = shapes(i).Top  + shapes(i).Height
    Next i

    Dim cX As Single: cX = (bL + bR) / 2
    Dim cY As Single: cY = (bT + bB) / 2

    For Each shp In shapes
        shp.Left   = cX + (shp.Left - cX) * factor
        shp.Top    = cY + (shp.Top  - cY) * factor
        shp.Width  = shp.Width  * factor
        shp.Height = shp.Height * factor
    Next shp

    Dim pct As String: pct = Format(factor * 100, "0") & "%"
    MCore.PushUndo "scale", "Scale " & pct & " (" & shapes.Count & " shapes)", states
    Exit Sub
Err1: MsgBox "Scale error: " & Err.Description, vbExclamation
End Sub

' ============================================================
' Sort helpers
' ============================================================

Private Sub SortByLeft(ByRef arr() As Shape)
    Dim i As Long, j As Long, tmp As Shape
    For i = LBound(arr) To UBound(arr) - 1
        For j = i + 1 To UBound(arr)
            If arr(j).Left < arr(i).Left Then Set tmp = arr(i): Set arr(i) = arr(j): Set arr(j) = tmp
        Next j
    Next i
End Sub

Private Sub SortByTop(ByRef arr() As Shape)
    Dim i As Long, j As Long, tmp As Shape
    For i = LBound(arr) To UBound(arr) - 1
        For j = i + 1 To UBound(arr)
            If arr(j).Top < arr(i).Top Then Set tmp = arr(i): Set arr(i) = arr(j): Set arr(j) = tmp
        Next j
    Next i
End Sub

Private Sub SortByTopLeft(ByRef arr() As Shape)
    ' Sort by Top first, then Left (reading order)
    Dim i As Long, j As Long, tmp As Shape
    For i = LBound(arr) To UBound(arr) - 1
        For j = i + 1 To UBound(arr)
            Dim swap As Boolean: swap = False
            If arr(j).Top < arr(i).Top - 5 Then
                swap = True
            ElseIf Abs(arr(j).Top - arr(i).Top) <= 5 Then
                If arr(j).Left < arr(i).Left Then swap = True
            End If
            If swap Then Set tmp = arr(i): Set arr(i) = arr(j): Set arr(j) = tmp
        Next j
    Next i
End Sub
