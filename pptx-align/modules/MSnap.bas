Attribute VB_Name = "MSnap"
Option Explicit

' ============================================================
' MSnap.bas — Universal Snap Engine
' ============================================================
'
' SnapLine array format (index → content):
'   0  Position:    Single  — x or y coordinate in points
'   1  Axis:        String  — "V" (vertical snap line, constrains x) or "H" (horizontal, constrains y)
'   2  SourceID:    Long    — Shape.Id that generated this line
'   3  SourceLabel: String  — human-readable, e.g. "Table1.Col3.Right"
'   4  EdgeType:    String  — "left", "right", "top", "bottom"
'   5  IsTableLine: Boolean — True for table internal grid lines, False for regular shape edges
'
' Center snap lines are intentionally excluded. Edge-to-edge alignment is the primary use case;
' center lines create false positives in move mode when a shape center happens to be near an edge.
'
' Table lines are given priority over regular shape edges in FindNearestSnap. This prevents a
' nearby shape's coincidental edge from winning over the table column the user was aiming for.
'
' Note: VBA UDTs cannot be stored in Collections, so snap lines are plain Variant arrays.

Private Const DEFAULT_THRESHOLD As Single = 15   ' points (~0.5 cm)

' ============================================================
' Public Entry Point
' ============================================================

Public Sub SnapEdge(ByVal edgeName As String, Optional ByVal threshold As Single = 0)
    ' Snaps one edge of the selected shape to the nearest snap line.
    ' edgeName: "left", "right", "top", "bottom"
    ' The shape MOVES to align that edge — size is always preserved.
    If threshold <= 0 Then threshold = DEFAULT_THRESHOLD

    Dim shp As Shape
    Set shp = MCore.GetSelectedShape()
    If shp Is Nothing Then
        MsgBox "Select a single shape to snap.", vbInformation, "PPTX.align"
        Exit Sub
    End If

    ' Capture geometry before any changes so undo can restore it
    Dim states As New Collection
    states.Add MCore.CaptureShapeState(shp)

    Dim snapLines As Collection
    Set snapLines = CollectSnapLines(ActiveWindow.View.Slide, shp.Id)

    ' Determine which position and axis to search
    Dim pos As Single
    Dim axis As String
    Select Case LCase(edgeName)
        Case "left":   pos = shp.Left:                axis = "V"
        Case "right":  pos = shp.Left + shp.Width:    axis = "V"
        Case "top":    pos = shp.Top:                 axis = "H"
        Case "bottom": pos = shp.Top + shp.Height:    axis = "H"
    End Select

    Dim snap As Variant
    snap = FindNearestSnap(pos, axis, snapLines, threshold)

    Dim snapLabel As String
    Dim friendlyName As String
    friendlyName = UCase(Left(edgeName, 1)) & Mid(edgeName, 2)

    If IsNull(snap) Then
        snapLabel = ""
    Else
        ' Move the shape so the specified edge lands on the snap target
        Select Case LCase(edgeName)
            Case "left":   shp.Left = snap(0)
            Case "right":  shp.Left = snap(0) - shp.Width
            Case "top":    shp.Top = snap(0)
            Case "bottom": shp.Top = snap(0) - shp.Height
        End Select
        snapLabel = snap(3)
    End If

    Dim desc As String
    If snapLabel = "" Then
        desc = "Snap " & friendlyName & " (nothing in range)"
    Else
        desc = "Snap " & friendlyName & " -> " & snapLabel
    End If
    MCore.PushUndo "snap", desc, states
End Sub

Public Sub ResizeEdge(ByVal edgeName As String, Optional ByVal threshold As Single = 0)
    ' Resizes the selected shape by snapping one edge to the nearest snap line.
    ' The OPPOSITE edge stays fixed — only the named edge moves, changing size.
    '   "left"   → left edge snaps, right edge anchored  (width changes)
    '   "right"  → right edge snaps, left edge anchored   (width changes)
    '   "top"    → top edge snaps, bottom edge anchored    (height changes)
    '   "bottom" → bottom edge snaps, top edge anchored    (height changes)
    If threshold <= 0 Then threshold = DEFAULT_THRESHOLD

    Dim shp As Shape
    Set shp = MCore.GetSelectedShape()
    If shp Is Nothing Then
        MsgBox "Select a single shape to resize.", vbInformation, "PPTX.align"
        Exit Sub
    End If

    Dim states As New Collection
    states.Add MCore.CaptureShapeState(shp)

    Dim snapLines As Collection
    Set snapLines = CollectSnapLines(ActiveWindow.View.Slide, shp.Id)

    Dim pos As Single
    Dim axis As String
    Select Case LCase(edgeName)
        Case "left":   pos = shp.Left:                axis = "V"
        Case "right":  pos = shp.Left + shp.Width:    axis = "V"
        Case "top":    pos = shp.Top:                 axis = "H"
        Case "bottom": pos = shp.Top + shp.Height:    axis = "H"
    End Select

    Dim snap As Variant
    snap = FindNearestSnap(pos, axis, snapLines, threshold)

    Dim snapLabel As String
    Dim friendlyName As String
    friendlyName = UCase(Left(edgeName, 1)) & Mid(edgeName, 2)

    If IsNull(snap) Then
        snapLabel = ""
    Else
        Select Case LCase(edgeName)
            Case "left"
                ' Anchor right edge, move left edge
                Dim origRight As Single: origRight = shp.Left + shp.Width
                shp.Left = snap(0)
                shp.Width = origRight - snap(0)
            Case "right"
                ' Anchor left edge, stretch/shrink width
                shp.Width = snap(0) - shp.Left
            Case "top"
                ' Anchor bottom edge, move top edge
                Dim origBottom As Single: origBottom = shp.Top + shp.Height
                shp.Top = snap(0)
                shp.Height = origBottom - snap(0)
            Case "bottom"
                ' Anchor top edge, stretch/shrink height
                shp.Height = snap(0) - shp.Top
        End Select
        snapLabel = snap(3)
    End If

    Dim desc As String
    If snapLabel = "" Then
        desc = "Resize " & friendlyName & " (nothing in range)"
    Else
        desc = "Resize " & friendlyName & " -> " & snapLabel
    End If
    MCore.PushUndo "snap", desc, states
End Sub

' ============================================================
' Snap Line Collection
' ============================================================

Public Function CollectSnapLines(ByVal sld As Slide, ByVal excludeShapeID As Long) As Collection
    ' Builds the full set of snap lines from every shape on the slide except the target.
    Dim result As New Collection
    Dim shp As Shape
    Dim sl As Variant
    Dim lines As Collection

    For Each shp In sld.Shapes
        If shp.Id <> excludeShapeID Then
            Set lines = GetShapeSnapLines(shp)
            For Each sl In lines
                result.Add sl
            Next sl
        End If
    Next shp

    Set CollectSnapLines = result
End Function

Private Function GetShapeSnapLines(ByVal shp As Shape) As Collection
    Dim result As New Collection
    Dim L As Single, T As Single, W As Single, H As Single
    Dim sid As Long, sName As String
    Dim gl As Variant
    Dim gridLines As Collection

    ' For tables, extract internal column and row grid lines first
    If MCore.IsTable(shp) Then
        Set gridLines = GetTableGridLines(shp)
        For Each gl In gridLines
            result.Add gl
        Next gl
    End If

    ' Outer bounding box edges — applies to all shape types including tables
    On Error Resume Next
    L = shp.Left
    T = shp.Top
    W = shp.Width
    H = shp.Height
    sid = shp.Id
    sName = shp.Name
    If Err.Number <> 0 Then
        ' Shape type doesn't support geometry (e.g. some media shapes) — skip
        Err.Clear
        Set GetShapeSnapLines = result
        Exit Function
    End If
    On Error GoTo 0

    ' IsTableLine = False for all regular shape edges
    result.Add Array(L,     "V", sid, sName & ".Left",   "left",   False)
    result.Add Array(L + W, "V", sid, sName & ".Right",  "right",  False)
    result.Add Array(T,     "H", sid, sName & ".Top",    "top",    False)
    result.Add Array(T + H, "H", sid, sName & ".Bottom", "bottom", False)

    Set GetShapeSnapLines = result
End Function

Private Function GetTableGridLines(ByVal shp As Shape) As Collection
    ' Iterates a table's column widths and row heights to produce internal grid snap lines.
    ' These are the lines other shapes can align to — the key feature of this add-in.
    Dim result As New Collection
    Dim tbl As Table
    Dim sid As Long, sName As String
    Dim xAccum As Single, yAccum As Single
    Dim colW As Single, rowH As Single
    Dim c As Long, r As Long

    On Error Resume Next
    Set tbl = shp.Table
    If Err.Number <> 0 Or tbl Is Nothing Then
        Err.Clear
        Set GetTableGridLines = result
        Exit Function
    End If
    On Error GoTo 0

    sid = shp.Id
    sName = shp.Name
    xAccum = shp.Left
    yAccum = shp.Top

    ' Column boundaries → vertical snap lines
    For c = 1 To tbl.Columns.Count
        On Error Resume Next
        colW = tbl.Columns(c).Width
        If Err.Number <> 0 Then
            Err.Clear
        Else
            ' IsTableLine = True — these get priority in FindNearestSnap
            result.Add Array(xAccum, "V", sid, sName & ".Col" & c & ".Left",  "left",  True)
            xAccum = xAccum + colW
            result.Add Array(xAccum, "V", sid, sName & ".Col" & c & ".Right", "right", True)
        End If
        On Error GoTo 0
    Next c

    ' Row boundaries → horizontal snap lines
    For r = 1 To tbl.Rows.Count
        On Error Resume Next
        rowH = tbl.Rows(r).Height
        If Err.Number <> 0 Then
            Err.Clear
        Else
            result.Add Array(yAccum, "H", sid, sName & ".Row" & r & ".Top",    "top",    True)
            yAccum = yAccum + rowH
            result.Add Array(yAccum, "H", sid, sName & ".Row" & r & ".Bottom", "bottom", True)
        End If
        On Error GoTo 0
    Next r

    Set GetTableGridLines = result
End Function

' ============================================================
' Nearest Snap Finder
' ============================================================

Private Function FindNearestSnap(ByVal pos As Single, ByVal axis As String, _
    ByVal snapLines As Collection, ByVal threshold As Single) As Variant
    ' Two-pass search: table grid lines first, regular shape edges as fallback.
    ' This prevents a coincidental shape edge from beating the table column the user was aiming for.
    FindNearestSnap = Null
    Dim bestDist As Single
    Dim sl As Variant
    Dim dist As Single

    ' Pass 1: table grid lines only
    bestDist = threshold + 1
    For Each sl In snapLines
        If sl(1) = axis And sl(5) = True Then
            dist = Abs(sl(0) - pos)
            If dist < bestDist Then
                bestDist = dist
                FindNearestSnap = sl
            End If
        End If
    Next sl
    If Not IsNull(FindNearestSnap) Then Exit Function

    ' Pass 2: regular shape edges (only reached if no table line was in range)
    bestDist = threshold + 1
    For Each sl In snapLines
        If sl(1) = axis And sl(5) = False Then
            dist = Abs(sl(0) - pos)
            If dist < bestDist Then
                bestDist = dist
                FindNearestSnap = sl
            End If
        End If
    Next sl
End Function

