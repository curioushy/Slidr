Attribute VB_Name = "MText"
Option Explicit

' ============================================================
' MText.bas — Text Utilities
' ============================================================
' Text case transformation and targeted font find/replace.
' Case changes operate run-by-run so per-run formatting
' (bold, italic, color, size) is fully preserved.

' ============================================================
' Public Case API
' ============================================================

Public Sub CaseUpper():     ChangeCase "upper":    End Sub
Public Sub CaseLower():     ChangeCase "lower":    End Sub
Public Sub CaseTitleCase(): ChangeCase "title":    End Sub
Public Sub CaseSentence():  ChangeCase "sentence": End Sub

' ============================================================
' Core Case Engine
' ============================================================

Private Sub ChangeCase(ByVal caseType As String)
    On Error GoTo Err1
    Dim shapes As Collection: Set shapes = MCore.GetSelectedShapes()
    If shapes.Count = 0 Then
        MsgBox "Select one or more shapes first.", vbInformation, "Change Case"
        Exit Sub
    End If

    Dim states As New Collection
    Dim shp As Shape
    For Each shp In shapes: states.Add MCore.CaptureShapeState(shp): Next shp

    For Each shp In shapes
        On Error Resume Next
        ChangeCaseOnShape shp, caseType
        Err.Clear
        On Error GoTo Err1
    Next shp

    Dim desc As String
    Select Case caseType
        Case "upper":    desc = "UPPER CASE"
        Case "lower":    desc = "lower case"
        Case "title":    desc = "Title Case"
        Case "sentence": desc = "Sentence case"
    End Select
    MCore.PushUndo "text", desc & " (" & shapes.Count & " shape(s))", states
    Exit Sub
Err1: MsgBox "Change case error: " & Err.Description, vbExclamation
End Sub

Private Sub ChangeCaseOnShape(ByVal shp As Shape, ByVal caseType As String)
    If Not shp.HasTextFrame Then Exit Sub
    If Not shp.TextFrame.HasText Then Exit Sub

    On Error Resume Next
    Dim p As Long
    For p = 1 To shp.TextFrame.TextRange.Paragraphs.Count
        Dim para As TextRange: Set para = shp.TextFrame.TextRange.Paragraphs(p)
        Dim firstDone As Boolean: firstDone = False
        Dim r As Long
        For r = 1 To para.Runs.Count
            Dim run As TextRange: Set run = para.Runs(r)
            Dim orig As String: orig = run.Text
            If Len(orig) = 0 Then GoTo NextRun

            Dim newText As String
            Select Case caseType
                Case "upper"
                    newText = UCase(orig)
                Case "lower"
                    newText = LCase(orig)
                Case "title"
                    newText = TitleCase(orig)
                Case "sentence"
                    newText = LCase(orig)
                    ' Capitalise first non-space char in the paragraph
                    If Not firstDone Then
                        Dim ci As Long: ci = 1
                        Do While ci <= Len(newText) And Mid(newText, ci, 1) = " "
                            ci = ci + 1
                        Loop
                        If ci <= Len(newText) Then
                            Mid(newText, ci, 1) = UCase(Mid(newText, ci, 1))
                            firstDone = True
                        End If
                    End If
            End Select

            If newText <> orig Then run.Text = newText
            Err.Clear
NextRun:
        Next r
    Next p
    Err.Clear
    On Error GoTo 0
End Sub

Private Function TitleCase(ByVal s As String) As String
    ' Capitalise first letter after any whitespace boundary
    If Len(s) = 0 Then TitleCase = s: Exit Function
    Dim result As String: result = LCase(s)
    Dim capitalNext As Boolean: capitalNext = True
    Dim i As Long
    For i = 1 To Len(result)
        Dim ch As String: ch = Mid(result, i, 1)
        If ch = " " Or ch = vbTab Then
            capitalNext = True
        ElseIf capitalNext Then
            Mid(result, i, 1) = UCase(ch)
            capitalNext = False
        End If
    Next i
    TitleCase = result
End Function

' ============================================================
' Find & Replace Font (deck-wide, targeted)
' ============================================================

Public Function FindReplaceFont() As Long
    ' Use On Error Resume Next throughout — avoids GoTo handler interactions
    ' with inner functions that do their own error management.
    On Error Resume Next

    ' Collect all fonts currently in the deck for user reference
    Dim fontDict As Object: Set fontDict = CreateObject("Scripting.Dictionary")
    If Err.Number <> 0 Then
        MsgBox "Could not create dictionary object.", vbExclamation, "Find & Replace Font"
        FindReplaceFont = 0
        Exit Function
    End If

    Dim sld As Slide
    Dim shp As Shape
    For Each sld In ActivePresentation.Slides
        For Each shp In sld.Shapes
            CollectFontsInShape shp, fontDict
            Err.Clear
        Next shp
    Next sld

    Dim fontList As String: fontList = ""
    Dim fk As Variant
    For Each fk In fontDict.Keys
        fontList = fontList & "  " & CStr(fk) & vbCrLf
    Next fk
    Err.Clear

    On Error GoTo 0  ' re-enable normal error handling for InputBox interactions

    Dim fromFont As String
    fromFont = InputBox("Replace this font:" & vbCrLf & vbCrLf & _
        "Fonts in deck:" & vbCrLf & fontList, "Find & Replace Font", "")
    If Len(Trim(fromFont)) = 0 Then Exit Function

    Dim toFont As String
    toFont = InputBox("Replace with:", "Find & Replace Font", "Calibri")
    If Len(Trim(toFont)) = 0 Then Exit Function

    fromFont = Trim(fromFont)
    toFont = Trim(toFont)

    Dim replaced As Long: replaced = 0
    On Error Resume Next
    For Each sld In ActivePresentation.Slides
        For Each shp In sld.Shapes
            replaced = replaced + ReplaceFontInShape(shp, fromFont, toFont)
            Err.Clear
        Next shp
    Next sld
    On Error GoTo 0

    FindReplaceFont = replaced
End Function

Private Sub CollectFontsInShape(ByVal shp As Shape, ByRef fontDict As Object)
    On Error Resume Next
    If shp.HasTextFrame Then
        If shp.TextFrame.HasText Then
            Dim k As Long
            For k = 1 To shp.TextFrame.TextRange.Runs.Count
                Dim fn As String: fn = shp.TextFrame.TextRange.Runs(k).Font.Name
                If Err.Number = 0 And Len(fn) > 0 Then
                    If Not fontDict.Exists(fn) Then fontDict.Add fn, True
                End If
                Err.Clear
            Next k
        End If
    End If
    If MCore.IsTable(shp) Then
        Dim tbl As Table: Set tbl = shp.Table
        Dim r As Long, c As Long
        For r = 1 To tbl.Rows.Count
            For c = 1 To tbl.Columns.Count
                CollectFontsInShape tbl.Cell(r, c).Shape, fontDict
                Err.Clear
            Next c
        Next r
    End If
    Err.Clear
    On Error GoTo 0
End Sub

Private Function ReplaceFontInShape(ByVal shp As Shape, ByVal fromFont As String, _
    ByVal toFont As String) As Long
    Dim replaced As Long: replaced = 0
    On Error Resume Next
    If shp.HasTextFrame Then
        If shp.TextFrame.HasText Then
            Dim k As Long
            For k = 1 To shp.TextFrame.TextRange.Runs.Count
                Dim run As TextRange: Set run = shp.TextFrame.TextRange.Runs(k)
                If StrComp(run.Font.Name, fromFont, vbTextCompare) = 0 Then
                    run.Font.Name = toFont
                    If Err.Number = 0 Then replaced = replaced + 1 Else Err.Clear
                End If
                Err.Clear
            Next k
        End If
    End If
    If MCore.IsTable(shp) Then
        Dim tbl As Table: Set tbl = shp.Table
        Dim r As Long, c As Long
        For r = 1 To tbl.Rows.Count
            For c = 1 To tbl.Columns.Count
                replaced = replaced + ReplaceFontInShape(tbl.Cell(r, c).Shape, fromFont, toFont)
                Err.Clear
            Next c
        Next r
    End If
    Err.Clear
    On Error GoTo 0
    ReplaceFontInShape = replaced
End Function
