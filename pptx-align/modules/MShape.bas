Attribute VB_Name = "MShape"
Option Explicit

' ============================================================
' MShape.bas — Shape Transform Utilities
' ============================================================
' Rotate, flip, and replace AutoShape type while preserving
' position, size, text, fill, and line formatting.

' ============================================================
' Rotate
' ============================================================

Public Sub Rotate90CW():  RotateBy  90: End Sub
Public Sub Rotate90CCW(): RotateBy -90: End Sub

Public Sub RotateBy(ByVal degrees As Single)
    On Error GoTo Err1
    Dim shapes As Collection: Set shapes = MCore.GetSelectedShapes()
    If shapes.Count = 0 Then MsgBox "Select one or more shapes.", vbInformation: Exit Sub

    Dim states As New Collection
    Dim shp As Shape
    For Each shp In shapes: states.Add MCore.CaptureShapeState(shp): Next shp

    For Each shp In shapes
        On Error Resume Next
        shp.IncrementRotation degrees
        Err.Clear
        On Error GoTo Err1
    Next shp

    MCore.PushUndo "rotate", "Rotate " & degrees & ChrW(176) & " (" & shapes.Count & ")", states
    Exit Sub
Err1: MsgBox "Rotate error: " & Err.Description, vbExclamation
End Sub

Public Sub ResetRotation()
    On Error GoTo Err1
    Dim shapes As Collection: Set shapes = MCore.GetSelectedShapes()
    If shapes.Count = 0 Then MsgBox "Select one or more shapes.", vbInformation: Exit Sub

    Dim states As New Collection
    Dim shp As Shape
    For Each shp In shapes: states.Add MCore.CaptureShapeState(shp): Next shp

    For Each shp In shapes
        On Error Resume Next
        shp.Rotation = 0
        Err.Clear
        On Error GoTo Err1
    Next shp

    MCore.PushUndo "rotate", "Reset rotation (" & shapes.Count & ")", states
    Exit Sub
Err1: MsgBox "Reset rotation error: " & Err.Description, vbExclamation
End Sub

' ============================================================
' Flip
' ============================================================

Public Sub FlipH(): FlipShapes msoFlipHorizontal, "Flip H": End Sub
Public Sub FlipV(): FlipShapes msoFlipVertical,   "Flip V": End Sub

Private Sub FlipShapes(ByVal flipType As MsoFlipCmd, ByVal desc As String)
    On Error GoTo Err1
    Dim shapes As Collection: Set shapes = MCore.GetSelectedShapes()
    If shapes.Count = 0 Then MsgBox "Select one or more shapes.", vbInformation: Exit Sub

    Dim states As New Collection
    Dim shp As Shape
    For Each shp In shapes: states.Add MCore.CaptureShapeState(shp): Next shp

    For Each shp In shapes
        On Error Resume Next
        shp.Flip flipType
        Err.Clear
        On Error GoTo Err1
    Next shp

    MCore.PushUndo "flip", desc & " (" & shapes.Count & ")", states
    Exit Sub
Err1: MsgBox "Flip error: " & Err.Description, vbExclamation
End Sub

' ============================================================
' Replace Shape Type
' ============================================================
' Changes the AutoShapeType of selected shapes while keeping
' position, size, text, fill and line intact.
' Only works on AutoShapes — pictures, tables, etc. are skipped.

Public Sub ReplaceShapeType()
    On Error GoTo Err1
    Dim shapes As Collection: Set shapes = MCore.GetSelectedShapes()
    If shapes.Count = 0 Then MsgBox "Select one or more shapes.", vbInformation: Exit Sub

    Dim prompt As String
    prompt = "Enter new shape number:" & vbCrLf & vbCrLf & _
             " 1  Rectangle" & vbCrLf & _
             " 2  Rounded Rectangle" & vbCrLf & _
             " 3  Oval / Circle" & vbCrLf & _
             " 4  Diamond" & vbCrLf & _
             " 5  Isosceles Triangle" & vbCrLf & _
             " 6  Right Triangle" & vbCrLf & _
             " 7  Parallelogram" & vbCrLf & _
             " 8  Hexagon" & vbCrLf & _
             " 9  Pentagon" & vbCrLf & _
             "10  Right Arrow" & vbCrLf & _
             "11  Chevron" & vbCrLf & _
             "12  Cross"

    Dim choice As String: choice = InputBox(prompt, "Replace Shape Type", "2")
    If Len(Trim(choice)) = 0 Then Exit Sub

    Dim idx As Long
    On Error Resume Next
    idx = CLng(Trim(choice))
    If Err.Number <> 0 Or idx < 1 Or idx > 12 Then
        Err.Clear
        MsgBox "Invalid choice (enter 1-12).", vbInformation
        Exit Sub
    End If
    On Error GoTo Err1

    ' Map choice to msoAutoShapeType constant
    Dim shapeTypes(1 To 12) As Long
    shapeTypes(1)  = msoShapeRectangle
    shapeTypes(2)  = msoShapeRoundedRectangle
    shapeTypes(3)  = msoShapeOval
    shapeTypes(4)  = msoShapeDiamond
    shapeTypes(5)  = msoShapeIsoscelesTriangle
    shapeTypes(6)  = msoShapeRightTriangle
    shapeTypes(7)  = msoShapeParallelogram
    shapeTypes(8)  = msoShapeHexagon
    shapeTypes(9)  = msoShapeRegularPentagon
    shapeTypes(10) = msoShapeRightArrow
    shapeTypes(11) = msoShapeChevron
    shapeTypes(12) = msoShapeCross

    Dim newType As Long: newType = shapeTypes(idx)

    Dim states As New Collection
    Dim shp As Shape
    For Each shp In shapes: states.Add MCore.CaptureShapeState(shp): Next shp

    Dim changed As Long: changed = 0
    Dim skipped As Long: skipped = 0
    For Each shp In shapes
        On Error Resume Next
        If shp.Type = msoAutoShape Or shp.Type = msoFreeform Then
            shp.AutoShapeType = newType
            If Err.Number = 0 Then
                changed = changed + 1
            Else
                Err.Clear
                skipped = skipped + 1
            End If
        Else
            skipped = skipped + 1
        End If
        On Error GoTo Err1
    Next shp

    If changed > 0 Then MCore.PushUndo "shape", "Replace shape type (" & changed & ")", states

    Dim msg As String: msg = changed & " shape(s) converted."
    If skipped > 0 Then msg = msg & vbCrLf & skipped & " skipped (not AutoShapes)."
    MsgBox msg, vbInformation, "Replace Shape Type"
    Exit Sub
Err1: MsgBox "Replace shape type error: " & Err.Description, vbExclamation
End Sub
