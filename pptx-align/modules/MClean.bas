Attribute VB_Name = "MClean"
Option Explicit

' ============================================================
' MClean.bas — Deck Cleaning Utilities
' ============================================================
' Clear speaker notes, report / unhide hidden slides,
' and strip personal metadata and comments.

' ============================================================
' Notes
' ============================================================

Public Function ClearAllNotes() As Long
    On Error GoTo Err1
    Dim total As Long: total = 0
    Dim sld As Slide
    For Each sld In ActivePresentation.Slides
        On Error Resume Next
        Dim notesPH As Shape
        Set notesPH = sld.NotesPage.Shapes.Placeholders(2)
        If Err.Number = 0 Then
            If notesPH.HasTextFrame Then
                If notesPH.TextFrame.HasText Then
                    notesPH.TextFrame.TextRange.Text = ""
                    If Err.Number = 0 Then total = total + 1
                End If
            End If
        End If
        Err.Clear
        On Error GoTo Err1
    Next sld
    ClearAllNotes = total
    Exit Function
Err1: MsgBox "Clear notes error: " & Err.Description, vbExclamation
    ClearAllNotes = total
End Function

' ============================================================
' Hidden Slides
' ============================================================

Public Function GetHiddenSlideReport() As String
    Dim msg As String: msg = "HIDDEN SLIDES" & vbCrLf
    Dim hiddenCount As Long: hiddenCount = 0
    Dim sld As Slide
    For Each sld In ActivePresentation.Slides
        On Error Resume Next
        If sld.SlideShowTransition.Hidden = msoTrue Then
            hiddenCount = hiddenCount + 1
            msg = msg & "  Slide " & sld.SlideIndex & ": " & sld.Name & vbCrLf
        End If
        Err.Clear
        On Error GoTo 0
    Next sld
    If hiddenCount = 0 Then
        msg = msg & "  No hidden slides found."
    Else
        msg = msg & vbCrLf & hiddenCount & " hidden slide(s)."
    End If
    GetHiddenSlideReport = msg
End Function

Public Function UnhideAllSlides() As Long
    On Error GoTo Err1
    Dim total As Long: total = 0
    Dim sld As Slide
    For Each sld In ActivePresentation.Slides
        On Error Resume Next
        If sld.SlideShowTransition.Hidden = msoTrue Then
            sld.SlideShowTransition.Hidden = msoFalse
            If Err.Number = 0 Then total = total + 1
        End If
        Err.Clear
        On Error GoTo Err1
    Next sld
    UnhideAllSlides = total
    Exit Function
Err1: MsgBox "Unhide slides error: " & Err.Description, vbExclamation
    UnhideAllSlides = total
End Function

' ============================================================
' Metadata
' ============================================================

Public Sub RemoveMetadata()
    On Error GoTo Err1
    Dim pres As Presentation: Set pres = ActivePresentation
    Dim props As DocumentProperties
    Set props = pres.BuiltinDocumentProperties

    Dim cleared As Long: cleared = 0

    ' Clear text-based built-in properties
    Dim propNames As Variant
    propNames = Array("Author", "Last Author", "Company", "Manager", _
                      "Comments", "Category", "Keywords", "Subject")
    Dim pn As Variant
    For Each pn In propNames
        On Error Resume Next
        Dim dp As DocumentProperty
        Set dp = props(CStr(pn))
        If Err.Number = 0 Then
            If dp.Type = msoPropertyTypeString Then
                dp.Value = ""
                If Err.Number = 0 Then cleared = cleared + 1
            End If
        End If
        Err.Clear
    Next pn
    On Error GoTo Err1

    ' Delete slide comments (deck-wide)
    Dim commentCount As Long: commentCount = 0
    Dim sld As Slide
    For Each sld In pres.Slides
        On Error Resume Next
        Dim j As Long
        For j = sld.Comments.Count To 1 Step -1
            sld.Comments.Item(j).Delete
            If Err.Number = 0 Then commentCount = commentCount + 1
            Err.Clear
        Next j
        On Error GoTo Err1
    Next sld

    MsgBox cleared & " metadata field(s) cleared." & vbCrLf & _
           commentCount & " comment(s) deleted.", vbInformation, "Remove Metadata"
    Exit Sub
Err1: MsgBox "Remove metadata error: " & Err.Description, vbExclamation
End Sub
