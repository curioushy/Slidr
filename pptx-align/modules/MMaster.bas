Attribute VB_Name = "MMaster"
Option Explicit

' ============================================================
' MMaster.bas  —  Slide Master Management
' ============================================================
' Uses Presentation.Designs collection (correct PPT VBA API).
' Each Design has .SlideMaster (a Master object) and .Name.

' ============================================================
' Summary / Listing
' ============================================================

Public Function GetMasterSummary() As String
    On Error GoTo Err1
    Dim pres As Presentation: Set pres = ActivePresentation

    ' Build slide-count-per-design lookup
    Dim usage As Object: Set usage = CreateObject("Scripting.Dictionary")
    Dim sld As Slide
    For Each sld In pres.Slides
        On Error Resume Next
        Dim dName As String: dName = sld.Design.Name
        On Error GoTo Err1
        If Len(dName) > 0 Then
            If usage.Exists(dName) Then
                usage(dName) = usage(dName) + 1
            Else
                usage(dName) = 1
            End If
        End If
    Next sld

    Dim txt As String
    txt = "SLIDE MASTERS (" & pres.Designs.Count & " designs)" & vbCrLf
    txt = txt & String(38, "-") & vbCrLf

    Dim i As Long
    For i = 1 To pres.Designs.Count
        Dim des As Design: Set des = pres.Designs(i)
        Dim cnt As Long: cnt = 0
        If usage.Exists(des.Name) Then cnt = usage(des.Name)

        Dim layoutCount As Long: layoutCount = 0
        On Error Resume Next
        Dim lyt As CustomLayout
        For Each lyt In des.SlideMaster.CustomLayouts: layoutCount = layoutCount + 1: Next lyt
        On Error GoTo Err1

        txt = txt & "Design " & i & ": " & des.Name & vbCrLf
        txt = txt & "  Layouts : " & layoutCount & vbCrLf
        txt = txt & "  Slides  : " & cnt & IIf(cnt = 0, "  (unused)", "") & vbCrLf
    Next i

    GetMasterSummary = txt
    Exit Function
Err1:
    GetMasterSummary = "Error: " & Err.Description
End Function

' ============================================================
' Delete Unused Designs
' ============================================================

Public Function DeleteUnusedMasters() As Long
    On Error GoTo Err1
    Dim pres As Presentation: Set pres = ActivePresentation
    If pres.Designs.Count < 2 Then
        DeleteUnusedMasters = 0: Exit Function
    End If

    ' Collect names of designs in use
    Dim used As Object: Set used = CreateObject("Scripting.Dictionary")
    Dim sld As Slide
    For Each sld In pres.Slides
        On Error Resume Next
        Dim dName As String: dName = sld.Design.Name
        On Error GoTo Err1
        If Len(dName) > 0 Then
            If Not used.Exists(dName) Then used(dName) = True
        End If
    Next sld

    ' Delete backwards by index
    Dim deleted As Long: deleted = 0
    Dim i As Long
    For i = pres.Designs.Count To 1 Step -1
        If pres.Designs.Count < 2 Then Exit For
        Dim des As Design: Set des = pres.Designs(i)
        If Not used.Exists(des.Name) Then
            On Error Resume Next
            pres.Designs(i).Delete
            If Err.Number = 0 Then deleted = deleted + 1 Else Err.Clear
            On Error GoTo Err1
        End If
    Next i

    DeleteUnusedMasters = deleted
    Exit Function
Err1:
    MsgBox "Delete unused designs error: " & Err.Description, vbExclamation
End Function

' ============================================================
' Consolidate — reassign all slides to design 1
' ============================================================

Public Function ConsolidateToFirstMaster() As Long
    On Error GoTo Err1
    Dim pres As Presentation: Set pres = ActivePresentation
    If pres.Designs.Count < 2 Then
        ConsolidateToFirstMaster = 0: Exit Function
    End If

    Dim targetDesign As Design: Set targetDesign = pres.Designs(1)
    Dim targetLayout As CustomLayout: Set targetLayout = targetDesign.SlideMaster.CustomLayouts(1)

    Dim moved As Long: moved = 0
    Dim sld As Slide
    For Each sld In pres.Slides
        On Error Resume Next
        If sld.Design.Name <> targetDesign.Name Then
            sld.Design = targetDesign
            sld.CustomLayout = targetLayout
            If Err.Number = 0 Then moved = moved + 1 Else Err.Clear
        End If
        On Error GoTo Err1
    Next sld

    ConsolidateToFirstMaster = moved
    Exit Function
Err1:
    MsgBox "Consolidate designs error: " & Err.Description, vbExclamation
End Function

' ============================================================
' Sync Font from Current Slide to All Masters
' ============================================================

Public Function SyncFontToMasters() As Long
    On Error GoTo Err1
    Dim srcSld As Slide
    On Error Resume Next
    Set srcSld = ActiveWindow.View.Slide
    On Error GoTo Err1
    If srcSld Is Nothing Then
        MsgBox "Could not get current slide.", vbInformation
        Exit Function
    End If

    Dim tFont As String, tSize As Single, tBold As Boolean, tColor As Long
    Dim hasTitle As Boolean: hasTitle = False
    Dim bFont As String, bSize As Single, bBold As Boolean, bColor As Long
    Dim hasBody  As Boolean: hasBody  = False

    Dim shp As Shape
    For Each shp In srcSld.Shapes
        On Error Resume Next
        If shp.Type = msoPlaceholder Then
            Dim phType As Long: phType = shp.PlaceholderFormat.Type
            If Err.Number <> 0 Then Err.Clear: GoTo SyncNextShape
            If Not shp.HasTextFrame Then GoTo SyncNextShape
            Dim tr As TextRange: Set tr = shp.TextFrame.TextRange
            If Err.Number <> 0 Then Err.Clear: GoTo SyncNextShape
            Select Case phType
                Case ppPlaceholderTitle, ppPlaceholderCenterTitle, ppPlaceholderVerticalTitle
                    tFont = tr.Font.Name: tSize = tr.Font.Size
                    tBold = (tr.Font.Bold = msoTrue)
                    tColor = tr.Font.Color.RGB
                    If Err.Number = 0 Then hasTitle = True
                    Err.Clear
                Case ppPlaceholderBody, ppPlaceholderSubtitle, ppPlaceholderObject, ppPlaceholderVerticalBody
                    bFont = tr.Font.Name: bSize = tr.Font.Size
                    bBold = (tr.Font.Bold = msoTrue)
                    bColor = tr.Font.Color.RGB
                    If Err.Number = 0 Then hasBody = True
                    Err.Clear
            End Select
            If hasTitle And hasBody Then
                On Error GoTo Err1
                GoTo SyncDoneScanning
            End If
        End If
SyncNextShape:
        Err.Clear
    Next shp
    On Error GoTo Err1
SyncDoneScanning:

    If Not hasTitle And Not hasBody Then
        MsgBox "No title or body placeholder found on Slide " & srcSld.SlideIndex & ".", vbInformation
        Exit Function
    End If

    Dim matched As Long: matched = 0
    Dim i As Long
    For i = 1 To ActivePresentation.Designs.Count
        Dim des As Design: Set des = ActivePresentation.Designs(i)
        Dim mstr As Master: Set mstr = des.SlideMaster
        matched = matched + ApplyFontToShapes(mstr.Shapes, _
            tFont, tSize, tBold, tColor, hasTitle, _
            bFont, bSize, bBold, bColor, hasBody)
        Dim lyt As CustomLayout
        For Each lyt In mstr.CustomLayouts
            matched = matched + ApplyFontToShapes(lyt.Shapes, _
                tFont, tSize, tBold, tColor, hasTitle, _
                bFont, bSize, bBold, bColor, hasBody)
        Next lyt
    Next i

    SyncFontToMasters = matched
    Exit Function
Err1:
    MsgBox "Sync font to masters error: " & Err.Description, vbExclamation
End Function

Private Function ApplyFontToShapes(ByVal shapes As Object, _
    ByVal tFont As String, ByVal tSize As Single, ByVal tBold As Boolean, ByVal tColor As Long, ByVal doTitle As Boolean, _
    ByVal bFont As String, ByVal bSize As Single, ByVal bBold As Boolean, ByVal bColor As Long, ByVal doBody As Boolean) As Long
    Dim matched As Long: matched = 0
    Dim shp As Shape
    On Error Resume Next
    For Each shp In shapes
        If shp.Type = msoPlaceholder Then
            Dim phType As Long: phType = shp.PlaceholderFormat.Type
            If Err.Number <> 0 Then Err.Clear: GoTo ApplyNextShape
            If Not shp.HasTextFrame Then GoTo ApplyNextShape
            Dim tr As TextRange: Set tr = shp.TextFrame.TextRange
            If Err.Number <> 0 Then Err.Clear: GoTo ApplyNextShape
            Select Case phType
                Case ppPlaceholderTitle, ppPlaceholderCenterTitle, ppPlaceholderVerticalTitle
                    If doTitle Then
                        If Len(tFont) > 0 Then tr.Font.Name = tFont
                        If tSize > 0 Then tr.Font.Size = tSize
                        tr.Font.Bold = IIf(tBold, msoTrue, msoFalse)
                        tr.Font.Color.RGB = tColor
                        If Err.Number = 0 Then matched = matched + 1 Else Err.Clear
                    End If
                Case ppPlaceholderBody, ppPlaceholderSubtitle, ppPlaceholderObject, ppPlaceholderVerticalBody
                    If doBody Then
                        If Len(bFont) > 0 Then tr.Font.Name = bFont
                        If bSize > 0 Then tr.Font.Size = bSize
                        tr.Font.Bold = IIf(bBold, msoTrue, msoFalse)
                        tr.Font.Color.RGB = bColor
                        If Err.Number = 0 Then matched = matched + 1 Else Err.Clear
                    End If
            End Select
        End If
ApplyNextShape:
        Err.Clear
    Next shp
    ApplyFontToShapes = matched
End Function
