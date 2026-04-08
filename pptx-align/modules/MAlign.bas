Attribute VB_Name = "MAlign"
Option Explicit

' ============================================================
' MAlign.bas — Align to Reference
' ============================================================
' User selects a reference shape, then aligns other shapes to it.
' Reference persists until cleared or a new one is set.

Private mRefSlideIndex As Long
Private mRefShapeID As Long
Private mRefSet As Boolean

' ============================================================
' Reference Management
' ============================================================

Public Sub SetReference()
    Dim shp As Shape
    Set shp = MCore.GetSelectedShape()
    If shp Is Nothing Then
        MsgBox "Select a single shape to use as reference.", vbInformation, "PPTX.align"
        Exit Sub
    End If

    mRefSlideIndex = shp.Parent.SlideIndex
    mRefShapeID = shp.Id
    mRefSet = True
End Sub

Public Sub ClearReference()
    mRefSet = False
    mRefSlideIndex = 0
    mRefShapeID = 0
End Sub

Public Function HasReference() As Boolean
    HasReference = mRefSet
End Function

Public Function GetRefShapeName() As String
    ' Returns the name of the reference shape, or empty string if none set.
    GetRefShapeName = ""
    If Not mRefSet Then Exit Function
    On Error Resume Next
    Dim shp As Shape: Set shp = GetRefShape()
    If Not shp Is Nothing Then GetRefShapeName = shp.Name
    On Error GoTo 0
End Function

Private Function GetRefShape() As Shape
    ' Resolves stored SlideIndex + ShapeID back to a Shape object.
    ' Returns Nothing and auto-clears if the shape no longer exists.
    Set GetRefShape = Nothing
    If Not mRefSet Then Exit Function

    On Error Resume Next
    Dim sld As Slide
    Set sld = ActivePresentation.Slides(mRefSlideIndex)
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        ClearReference
        MsgBox "Reference shape no longer exists (slide removed).", vbExclamation, "PPTX.align"
        Exit Function
    End If
    On Error GoTo 0

    Dim shp As Shape
    Dim i As Long
    For i = 1 To sld.Shapes.Count
        On Error Resume Next
        If sld.Shapes(i).Id = mRefShapeID Then
            Set shp = sld.Shapes(i)
        End If
        On Error GoTo 0
        If Not shp Is Nothing Then Exit For
    Next i

    If shp Is Nothing Then
        ClearReference
        MsgBox "Reference shape was deleted.", vbExclamation, "PPTX.align"
        Exit Function
    End If

    Set GetRefShape = shp
End Function


' ============================================================
' Align Operations
' ============================================================
' All operations: validate ref, get targets, capture undo, apply, update display.
' Multi-select supported — the ref shape is skipped if it's in the selection.

Private Function PrepareAlign(ByRef ref As Shape, ByRef targets As Collection, _
    ByRef states As Collection, ByVal opName As String) As Boolean
    ' Common setup for all align ops. Returns False if we can't proceed.
    PrepareAlign = False

    If Not mRefSet Then
        MsgBox "Set a reference shape first.", vbInformation, "PPTX.align"
        Exit Function
    End If

    Set ref = GetRefShape()
    If ref Is Nothing Then Exit Function

    Set targets = MCore.GetSelectedShapes()
    If targets.Count = 0 Then
        MsgBox "Select one or more shapes to align.", vbInformation, "PPTX.align"
        Exit Function
    End If

    ' Check same slide
    Dim tgt As Shape
    For Each tgt In targets
        If tgt.Parent.SlideIndex <> mRefSlideIndex Then
            MsgBox "Reference and target must be on the same slide.", vbExclamation, "PPTX.align"
            Exit Function
        End If
    Next tgt

    ' Build undo states, skipping the ref shape itself
    Set states = New Collection
    Dim filtered As New Collection
    For Each tgt In targets
        If tgt.Id <> mRefShapeID Then
            states.Add MCore.CaptureShapeState(tgt)
            filtered.Add tgt
        End If
    Next tgt

    Set targets = filtered
    If targets.Count = 0 Then
        MsgBox "Select shapes other than the reference.", vbInformation, "PPTX.align"
        Exit Function
    End If

    PrepareAlign = True
End Function

Private Sub FinishAlign(ByVal opName As String, ByVal states As Collection)
    MCore.PushUndo "align", opName, states
End Sub

Public Sub AlignLeft()
    Dim ref As Shape, targets As Collection, states As Collection
    If Not PrepareAlign(ref, targets, states, "Align Left") Then Exit Sub

    Dim tgt As Shape
    For Each tgt In targets
        tgt.Left = ref.Left
    Next tgt

    FinishAlign "Align Left", states
End Sub

Public Sub AlignTop()
    Dim ref As Shape, targets As Collection, states As Collection
    If Not PrepareAlign(ref, targets, states, "Align Top") Then Exit Sub

    Dim tgt As Shape
    For Each tgt In targets
        tgt.Top = ref.Top
    Next tgt

    FinishAlign "Align Top", states
End Sub

Public Sub AlignRight()
    Dim ref As Shape, targets As Collection, states As Collection
    If Not PrepareAlign(ref, targets, states, "Align Right") Then Exit Sub

    Dim tgt As Shape
    For Each tgt In targets
        tgt.Left = ref.Left + ref.Width - tgt.Width
    Next tgt

    FinishAlign "Align Right", states
End Sub

Public Sub AlignBottom()
    Dim ref As Shape, targets As Collection, states As Collection
    If Not PrepareAlign(ref, targets, states, "Align Bottom") Then Exit Sub

    Dim tgt As Shape
    For Each tgt In targets
        tgt.Top = ref.Top + ref.Height - tgt.Height
    Next tgt

    FinishAlign "Align Bottom", states
End Sub

Public Sub MatchWidth()
    Dim ref As Shape, targets As Collection, states As Collection
    If Not PrepareAlign(ref, targets, states, "Match Width") Then Exit Sub

    Dim tgt As Shape
    For Each tgt In targets
        tgt.Width = ref.Width
    Next tgt

    FinishAlign "Match Width", states
End Sub

Public Sub MatchHeight()
    Dim ref As Shape, targets As Collection, states As Collection
    If Not PrepareAlign(ref, targets, states, "Match Height") Then Exit Sub

    Dim tgt As Shape
    For Each tgt In targets
        tgt.Height = ref.Height
    Next tgt

    FinishAlign "Match Height", states
End Sub

Public Sub MatchSize()
    Dim ref As Shape, targets As Collection, states As Collection
    If Not PrepareAlign(ref, targets, states, "Match Size") Then Exit Sub

    Dim tgt As Shape
    For Each tgt In targets
        tgt.Width = ref.Width
        tgt.Height = ref.Height
    Next tgt

    FinishAlign "Match Size", states
End Sub
