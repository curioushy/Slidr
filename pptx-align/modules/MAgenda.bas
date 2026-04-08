Attribute VB_Name = "MAgenda"
Option Explicit

' ============================================================
' MAgenda.bas — Agenda / TOC Slide Generator
' ============================================================
' Creates and refreshes an agenda slide from deck section names.
' The agenda slide is tagged SLIDR_AGENDA so Refresh can find it.

Private Const AGENDA_TAG As String = "SLIDR_AGENDA"
Private Const AGENDA_ITEM_TAG As String = "SLIDR_AGENDA_ITEM"
Private Const AGENDA_TAG_VAL As String = "1"

' ============================================================
' Public API
' ============================================================

Public Sub GenerateAgenda()
    On Error GoTo Err1

    Dim sec As SectionProperties
    Set sec = ActivePresentation.SectionProperties
    If sec.Count = 0 Then
        MsgBox "No sections found. Add sections to the deck first (Home > Section).", _
            vbInformation, "Generate Agenda"
        Exit Sub
    End If

    ' Collect section names (skip blank / "Default Section")
    Dim names() As String: ReDim names(1 To sec.Count)
    Dim cnt As Long: cnt = 0
    Dim s As Long
    For s = 1 To sec.Count
        Dim n As String: n = Trim(sec.Name(s))
        If Len(n) > 0 And n <> "Default Section" Then
            cnt = cnt + 1
            names(cnt) = n
        End If
    Next s

    If cnt = 0 Then
        MsgBox "No named sections found. Rename your sections first.", vbInformation, "Generate Agenda"
        Exit Sub
    End If
    ReDim Preserve names(1 To cnt)

    ' Find or create agenda slide
    Dim agendaSld As Slide
    Set agendaSld = FindAgendaSlide()

    If agendaSld Is Nothing Then
        ' Insert at position 2 (after title slide)
        Dim insertPos As Long: insertPos = 2
        If ActivePresentation.Slides.Count < 2 Then insertPos = 1

        Dim layout As CustomLayout
        Set layout = GetBlankLayout()

        Set agendaSld = ActivePresentation.Slides.AddSlide(insertPos, layout)
        ' Remove auto-added placeholders
        On Error Resume Next
        Dim ph As Shape
        For Each ph In agendaSld.Shapes
            If ph.Type = msoPlaceholder Then ph.Delete
        Next ph
        On Error GoTo Err1
        agendaSld.Tags.Add AGENDA_TAG, AGENDA_TAG_VAL
    Else
        ' Clear existing agenda items
        Dim k As Long
        For k = agendaSld.Shapes.Count To 1 Step -1
            On Error Resume Next
            If agendaSld.Shapes(k).Tags(AGENDA_ITEM_TAG) = AGENDA_TAG_VAL Then
                agendaSld.Shapes(k).Delete
            End If
            Err.Clear
            On Error GoTo Err1
        Next k
    End If

    ' Layout parameters
    Dim slideW As Single: slideW = ActivePresentation.PageSetup.SlideWidth
    Dim slideH As Single: slideH = ActivePresentation.PageSetup.SlideHeight
    Dim marginL As Single: marginL = slideW * 0.1
    Dim boxW As Single: boxW = slideW * 0.8

    ' Title box
    Dim titleBox As Shape
    Set titleBox = agendaSld.Shapes.AddTextbox(msoTextOrientationHorizontal, _
        marginL, slideH * 0.05, boxW, slideH * 0.1)
    titleBox.TextFrame.TextRange.Text = "Agenda"
    titleBox.TextFrame.TextRange.Font.Size = 28
    titleBox.TextFrame.TextRange.Font.Bold = msoTrue
    titleBox.Tags.Add AGENDA_ITEM_TAG, AGENDA_TAG_VAL

    ' Section items
    Dim itemH As Single: itemH = (slideH * 0.72) / cnt
    If itemH < 28 Then itemH = 28
    Dim marginTop As Single: marginTop = slideH * 0.18

    For s = 1 To cnt
        Dim itemTop As Single: itemTop = marginTop + (s - 1) * itemH
        Dim itemBox As Shape
        Set itemBox = agendaSld.Shapes.AddTextbox(msoTextOrientationHorizontal, _
            marginL + 10, itemTop, boxW - 10, itemH - 4)
        itemBox.TextFrame.TextRange.Text = s & ".   " & names(s)
        itemBox.TextFrame.TextRange.Font.Size = IIf(cnt <= 6, 18, 14)
        itemBox.TextFrame.WordWrap = msoTrue
        itemBox.Tags.Add AGENDA_ITEM_TAG, AGENDA_TAG_VAL
    Next s

    ActiveWindow.View.GotoSlide agendaSld.SlideIndex
    MsgBox "Agenda slide created with " & cnt & " section(s).", vbInformation, "Agenda"
    Exit Sub
Err1:
    MsgBox "Generate agenda error: " & Err.Description, vbExclamation
End Sub

Public Sub RefreshAgenda()
    On Error GoTo Err1
    Dim agendaSld As Slide: Set agendaSld = FindAgendaSlide()
    If agendaSld Is Nothing Then
        If MsgBox("No agenda slide found. Generate one?", vbYesNo + vbQuestion, "Refresh Agenda") = vbYes Then
            GenerateAgenda
        End If
    Else
        GenerateAgenda
    End If
    Exit Sub
Err1:
    MsgBox "Refresh agenda error: " & Err.Description, vbExclamation
End Sub

' ============================================================
' Helpers
' ============================================================

Private Function FindAgendaSlide() As Slide
    Dim sld As Slide
    For Each sld In ActivePresentation.Slides
        On Error Resume Next
        If sld.Tags(AGENDA_TAG) = AGENDA_TAG_VAL Then
            Set FindAgendaSlide = sld
            Exit Function
        End If
        Err.Clear
        On Error GoTo 0
    Next sld
    Set FindAgendaSlide = Nothing
End Function

Private Function GetBlankLayout() As CustomLayout
    Dim mstr As Master: Set mstr = ActivePresentation.SlideMaster
    Dim li As Long
    For li = 1 To mstr.CustomLayouts.Count
        If InStr(LCase(mstr.CustomLayouts(li).Name), "blank") > 0 Then
            Set GetBlankLayout = mstr.CustomLayouts(li)
            Exit Function
        End If
    Next li
    Set GetBlankLayout = mstr.CustomLayouts(mstr.CustomLayouts.Count)
End Function
