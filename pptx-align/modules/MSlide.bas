Attribute VB_Name = "MSlide"
Option Explicit

' ============================================================
' MSlide.bas  —  Slide Layout Tools
' ============================================================
' Three modes:
'   1. Layout capture  — snapshot shape positions by name
'   2. Apply layout    — paste to this slide or all slides
'   3. Placeholder sync — match by placeholder type across slides and masters

Private mCapture      As Object   ' Scripting.Dictionary: name -> Array(L,T,W,H)
Private mCaptureSlide As Long
Private mCaptureCount As Long

' ============================================================
' Layout Capture
' ============================================================

Public Sub CopyLayout()
    On Error GoTo Err1
    Dim sld As Slide: Set sld = GetCurrentSlide()
    If sld Is Nothing Then Exit Sub

    Set mCapture = CreateObject("Scripting.Dictionary")
    mCaptureSlide = sld.SlideIndex
    mCaptureCount = 0

    Dim shp As Shape
    For Each shp In sld.Shapes
        mCapture(shp.Name) = Array(shp.Left, shp.Top, shp.Width, shp.Height)
        mCaptureCount = mCaptureCount + 1
    Next shp
    Exit Sub
Err1:
    MsgBox "Copy layout error: " & Err.Description, vbExclamation
End Sub

Public Sub ClearCapture()
    Set mCapture = Nothing
    mCaptureSlide = 0
    mCaptureCount = 0
End Sub

Public Function GetCaptureInfo() As String
    If mCapture Is Nothing Or mCaptureCount = 0 Then
        GetCaptureInfo = "No layout captured"
    Else
        GetCaptureInfo = mCaptureCount & " shapes  |  Slide " & mCaptureSlide
    End If
End Function

Public Function HasCapture() As Boolean
    HasCapture = (Not mCapture Is Nothing) And (mCaptureCount > 0)
End Function

' ============================================================
' Apply Layout
' ============================================================

Public Function ApplyToCurrentSlide() As Long
    ' Returns number of matched shapes
    If Not HasCapture() Then MsgBox "No layout captured. Click Copy Layout first.", vbInformation: Exit Function
    Dim sld As Slide: Set sld = GetCurrentSlide()
    If sld Is Nothing Then Exit Function

    Dim states As New Collection
    Dim shp As Shape
    For Each shp In sld.Shapes: states.Add MCore.CaptureShapeState(shp): Next shp

    Dim matched As Long: matched = ApplyToSlide(sld)
    If matched > 0 Then MCore.PushUndo "slide", "Apply layout to Slide " & sld.SlideIndex, states
    ApplyToCurrentSlide = matched
End Function

Public Function ApplyToAllSlides() As Long
    ' Applies to every slide except the source, matched by shape name
    If Not HasCapture() Then MsgBox "No layout captured. Click Copy Layout first.", vbInformation: Exit Function

    Dim states As New Collection
    Dim sld As Slide
    Dim shp As Shape
    For Each sld In ActivePresentation.Slides
        For Each shp In sld.Shapes: states.Add MCore.CaptureShapeState(shp): Next shp
    Next sld

    Dim total As Long: total = 0
    For Each sld In ActivePresentation.Slides
        If sld.SlideIndex <> mCaptureSlide Then
            total = total + ApplyToSlide(sld)
        End If
    Next sld

    If total > 0 Then MCore.PushUndo "slide", "Apply layout to all slides (" & total & " matched)", states
    ApplyToAllSlides = total
End Function

Private Function ApplyToSlide(ByVal sld As Slide) As Long
    Dim matched As Long: matched = 0
    On Error Resume Next
    Dim shp As Shape
    For Each shp In sld.Shapes
        If mCapture.Exists(shp.Name) Then
            Dim pos As Variant: pos = mCapture(shp.Name)
            shp.Left   = CSng(pos(0))
            shp.Top    = CSng(pos(1))
            shp.Width  = CSng(pos(2))
            shp.Height = CSng(pos(3))
            If Err.Number = 0 Then matched = matched + 1 Else Err.Clear
        End If
    Next shp
    On Error GoTo 0
    ApplyToSlide = matched
End Function

' ============================================================
' Placeholder Type Sync  (across slides)
' ============================================================
' Reads position of a placeholder type from the CURRENT slide,
' then applies to the same placeholder type on ALL other slides.

Public Function SyncTitles() As Long
    SyncTitles = SyncPlaceholderType(Array(ppPlaceholderTitle, ppPlaceholderCenterTitle, ppPlaceholderVerticalTitle))
End Function

Public Function SyncBodies() As Long
    SyncBodies = SyncPlaceholderType(Array(ppPlaceholderBody, ppPlaceholderSubtitle, ppPlaceholderObject, ppPlaceholderVerticalBody))
End Function

Public Function SyncPageNumbers() As Long
    ' ppPlaceholderSlideNumber = 14
    SyncPageNumbers = SyncPlaceholderType(Array(14))
End Function

Public Function SyncFooters() As Long
    ' ppPlaceholderDateTime = 13, ppPlaceholderFooter = 15
    SyncFooters = SyncPlaceholderType(Array(13, 15))
End Function

Private Function SyncPlaceholderType(ByVal ptypes As Variant) As Long
    On Error GoTo Err1
    Dim srcSld As Slide: Set srcSld = GetCurrentSlide()
    If srcSld Is Nothing Then Exit Function

    ' Find reference position on current slide
    Dim refL As Single, refT As Single, refW As Single, refH As Single
    Dim found As Boolean: found = False
    Dim shp As Shape
    Dim t As Variant

    For Each shp In srcSld.Shapes
        If shp.Type = msoPlaceholder Then
            Dim phType As Long
            On Error Resume Next
            phType = shp.PlaceholderFormat.Type
            On Error GoTo Err1
            For Each t In ptypes
                If phType = CLng(t) Then
                    refL = shp.Left: refT = shp.Top
                    refW = shp.Width: refH = shp.Height
                    found = True: Exit For
                End If
            Next t
            If found Then Exit For
        End If
    Next shp

    If Not found Then
        MsgBox "No matching placeholder found on Slide " & srcSld.SlideIndex & ".", vbInformation
        Exit Function
    End If

    ' Capture undo
    Dim states As New Collection
    Dim sld As Slide
    For Each sld In ActivePresentation.Slides
        For Each shp In sld.Shapes: states.Add MCore.CaptureShapeState(shp): Next shp
    Next sld

    ' Apply to all other slides
    Dim matched As Long: matched = 0
    For Each sld In ActivePresentation.Slides
        If sld.SlideIndex <> srcSld.SlideIndex Then
            For Each shp In sld.Shapes
                If shp.Type = msoPlaceholder Then
                    On Error Resume Next
                    phType = shp.PlaceholderFormat.Type
                    Dim hit As Boolean: hit = False
                    For Each t In ptypes
                        If phType = CLng(t) Then hit = True: Exit For
                    Next t
                    If hit Then
                        shp.Left = refL: shp.Top = refT
                        shp.Width = refW: shp.Height = refH
                        If Err.Number = 0 Then matched = matched + 1 Else Err.Clear
                    End If
                    On Error GoTo Err1
                End If
            Next shp
        End If
    Next sld

    If matched > 0 Then MCore.PushUndo "slide", "Sync placeholder to " & matched & " slide(s)", states
    SyncPlaceholderType = matched
    Exit Function
Err1:
    MsgBox "Placeholder sync error: " & Err.Description, vbExclamation
End Function

' ============================================================
' Sync to All Slide Masters
' ============================================================
' Reads title + body placeholder positions from the current slide,
' then pushes those positions to every slide master and its layouts.
' This equalises layout across decks with multiple slide masters.

Public Function SyncToMasters() As Long
    On Error GoTo Err1
    Dim srcSld As Slide: Set srcSld = GetCurrentSlide()
    If srcSld Is Nothing Then Exit Function

    ' Collect reference positions from current slide
    Dim titleL As Single, titleT As Single, titleW As Single, titleH As Single
    Dim bodyL  As Single, bodyT  As Single, bodyW  As Single, bodyH  As Single
    Dim hasTitle As Boolean: hasTitle = False
    Dim hasBody  As Boolean: hasBody  = False

    Dim shp As Shape
    On Error Resume Next
    For Each shp In srcSld.Shapes
        If shp.Type = msoPlaceholder Then
            Dim phType As Long: phType = shp.PlaceholderFormat.Type
            Select Case phType
                Case ppPlaceholderTitle, ppPlaceholderCenterTitle, ppPlaceholderVerticalTitle
                    titleL = shp.Left: titleT = shp.Top
                    titleW = shp.Width: titleH = shp.Height
                    hasTitle = True
                Case ppPlaceholderBody, ppPlaceholderSubtitle, ppPlaceholderObject, ppPlaceholderVerticalBody
                    bodyL = shp.Left: bodyT = shp.Top
                    bodyW = shp.Width: bodyH = shp.Height
                    hasBody = True
            End Select
        End If
    Next shp
    On Error GoTo Err1

    If Not hasTitle And Not hasBody Then
        MsgBox "No title or body placeholder found on Slide " & srcSld.SlideIndex & ".", vbInformation
        Exit Function
    End If

    Dim matched As Long: matched = 0
    Dim i As Long
    For i = 1 To ActivePresentation.Designs.Count
        Dim des As Design: Set des = ActivePresentation.Designs(i)
        Dim mstr As Master: Set mstr = des.SlideMaster

        ' Update master-level shapes
        matched = matched + ApplyPosToShapes(mstr.Shapes, _
            titleL, titleT, titleW, titleH, hasTitle, _
            bodyL, bodyT, bodyW, bodyH, hasBody)

        ' Update each custom layout on this master
        Dim lyt As CustomLayout
        For Each lyt In mstr.CustomLayouts
            matched = matched + ApplyPosToShapes(lyt.Shapes, _
                titleL, titleT, titleW, titleH, hasTitle, _
                bodyL, bodyT, bodyW, bodyH, hasBody)
        Next lyt
    Next i

    SyncToMasters = matched
    Exit Function
Err1:
    MsgBox "Sync to masters error: " & Err.Description, vbExclamation
End Function

Private Function ApplyPosToShapes(ByVal shapes As Object, _
    ByVal tL As Single, ByVal tT As Single, ByVal tW As Single, ByVal tH As Single, ByVal doTitle As Boolean, _
    ByVal bL As Single, ByVal bT As Single, ByVal bW As Single, ByVal bH As Single, ByVal doBody As Boolean) As Long
    Dim matched As Long: matched = 0
    Dim shp As Shape
    On Error Resume Next
    For Each shp In shapes
        If shp.Type = msoPlaceholder Then
            Dim phType As Long: phType = shp.PlaceholderFormat.Type
            Select Case phType
                Case ppPlaceholderTitle, ppPlaceholderCenterTitle, ppPlaceholderVerticalTitle
                    If doTitle Then
                        shp.Left = tL: shp.Top = tT: shp.Width = tW: shp.Height = tH
                        If Err.Number = 0 Then matched = matched + 1 Else Err.Clear
                    End If
                Case ppPlaceholderBody, ppPlaceholderSubtitle, ppPlaceholderObject, ppPlaceholderVerticalBody
                    If doBody Then
                        shp.Left = bL: shp.Top = bT: shp.Width = bW: shp.Height = bH
                        If Err.Number = 0 Then matched = matched + 1 Else Err.Clear
                    End If
            End Select
        End If
    Next shp
    On Error GoTo 0
    ApplyPosToShapes = matched
End Function

' ============================================================
' Enforce Footers
' ============================================================
' Make footer / date-time / page-number placeholders visible on
' all slides. Optionally apply a font name and size.

Public Function EnforceFooters(Optional ByVal fontName As String = "", _
                                Optional ByVal fontSize As Single = 0) As Long
    On Error GoTo Err1
    Dim updated As Long: updated = 0

    ' Snapshot for undo
    Dim states As New Collection
    Dim sld As Slide
    Dim shp As Shape
    For Each sld In ActivePresentation.Slides
        For Each shp In sld.Shapes: states.Add MCore.CaptureShapeState(shp): Next shp
    Next sld

    For Each sld In ActivePresentation.Slides
        For Each shp In sld.Shapes
            If shp.Type = msoPlaceholder Then
                On Error Resume Next
                Dim phType As Long: phType = shp.PlaceholderFormat.Type
                ' 13 = DateTime, 14 = SlideNumber, 15 = Footer
                If Err.Number = 0 And (phType = 13 Or phType = 14 Or phType = 15) Then
                    shp.Visible = msoTrue
                    If Len(fontName) > 0 Then
                        shp.TextFrame.TextRange.Font.Name = fontName
                    End If
                    If fontSize > 0 Then
                        shp.TextFrame.TextRange.Font.Size = fontSize
                    End If
                    updated = updated + 1
                End If
                Err.Clear
                On Error GoTo Err1
            End If
        Next shp
    Next sld

    If updated > 0 Then
        MCore.PushUndo "slide", "Enforce footers (" & updated & " placeholders)", states
    End If
    EnforceFooters = updated
    Exit Function
Err1:
    MsgBox "Enforce footers error: " & Err.Description, vbExclamation
    EnforceFooters = updated
End Function

' ============================================================
' Helper
' ============================================================

Private Function GetCurrentSlide() As Slide
    On Error GoTo Err1
    Set GetCurrentSlide = ActiveWindow.View.Slide
    Exit Function
Err1:
    MsgBox "Could not get current slide. Make sure a slide is selected in Normal view.", vbInformation
    Set GetCurrentSlide = Nothing
End Function
