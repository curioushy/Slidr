Attribute VB_Name = "MAudit"
Option Explicit

' ============================================================
' MAudit.bas — Deck Audit Coordinator
' ============================================================
' Runs all audit checks and compiles results into a unified list.

Private mResults As Collection
Private mSummary As String

' ============================================================
' Public API
' ============================================================

Public Sub RunFullAudit()
    Set mResults = New Collection

    ' Color audit
    On Error Resume Next
    MColors.RunColorAudit
    If Err.Number <> 0 Then
        mResults.Add Array("ERROR", 0, "Color audit failed: " & Err.Description)
        Err.Clear
    Else
        On Error GoTo 0
        Dim outliers As Collection: Set outliers = MColors.GetOutlierList()
        Dim o As Variant
        For Each o In outliers
            mResults.Add Array("COLOR", 0, "Outlier " & CStr(o(0)) & " (x" & CStr(o(1)) & _
                ") -> " & CStr(o(2)) & " delta=" & CStr(o(4)))
        Next o
    End If
    On Error GoTo 0

    ' Font audit
    On Error Resume Next
    Dim fontResults As Collection: Set fontResults = AuditFonts()
    If Err.Number <> 0 Then
        mResults.Add Array("ERROR", 0, "Font audit failed: " & Err.Description)
        Err.Clear
    Else
        On Error GoTo 0
        Dim f As Variant
        For Each f In fontResults
            mResults.Add f
        Next f
    End If
    On Error GoTo 0

    ' Style audit
    On Error Resume Next
    Dim styleResults As Collection: Set styleResults = MStyles.AuditStyles()
    If Err.Number <> 0 Then
        mResults.Add Array("ERROR", 0, "Style audit failed: " & Err.Description)
        Err.Clear
    Else
        On Error GoTo 0
        Dim s As Variant
        For Each s In styleResults
            mResults.Add Array("STYLE", CLng(s(0)), _
                s(1) & " — " & CStr(s(4)) & ": expected " & CStr(s(5)) & ", actual " & CStr(s(6)))
        Next s
    End If
    On Error GoTo 0

    ' Build summary
    Dim colorCount As Long: colorCount = 0
    Dim fontCount As Long: fontCount = 0
    Dim styleCount As Long: styleCount = 0
    Dim errCount As Long: errCount = 0

    If Not outliers Is Nothing Then colorCount = outliers.Count
    If Not fontResults Is Nothing Then fontCount = fontResults.Count
    If Not styleResults Is Nothing Then styleCount = styleResults.Count

    Dim item As Variant
    For Each item In mResults
        If CStr(item(0)) = "ERROR" Then errCount = errCount + 1
    Next item

    mSummary = colorCount & " color outlier(s), " & fontCount & " font warning(s), " & _
        styleCount & " style drift(s)"
    If errCount > 0 Then mSummary = mSummary & ", " & errCount & " error(s)"
End Sub

Public Function GetResults() As Collection
    If mResults Is Nothing Then Set mResults = New Collection
    Set GetResults = mResults
End Function

Public Function GetSummary() As String
    GetSummary = mSummary
End Function

' ============================================================
' CheckFonts — standalone font check returning formatted report
' ============================================================

Public Function CheckFonts() As Variant
    ' Returns Array(reportText, warningCount, sizeCount)
    Dim safeFontDict As Object: Set safeFontDict = CreateObject("Scripting.Dictionary")
    Dim safeFonts As Variant
    safeFonts = Array("Calibri", "Calibri Light", "Arial", "Segoe UI", _
        "Times New Roman", "Verdana", "Tahoma", "Consolas", "Courier New")
    Dim sf As Variant
    For Each sf In safeFonts
        safeFontDict(CStr(sf)) = True
    Next sf

    Dim fontDict As Object: Set fontDict = CreateObject("Scripting.Dictionary")
    Dim sizeDict As Object: Set sizeDict = CreateObject("Scripting.Dictionary")

    Dim sld As Slide
    Dim shp As Shape
    For Each sld In ActivePresentation.Slides
        For Each shp In sld.Shapes
            ScanShapeFonts shp, sld.SlideIndex, fontDict, sizeDict
        Next shp
    Next sld

    Dim msg As String
    Dim warnings As Long: warnings = 0

    msg = "Fonts found (" & fontDict.Count & "):" & vbCrLf
    Dim fk As Variant
    For Each fk In fontDict.keys
        Dim marker As String
        If safeFontDict.Exists(CStr(fk)) Then
            marker = ""
        Else
            marker = "  ** NON-STANDARD"
            warnings = warnings + 1
        End If
        msg = msg & "  " & CStr(fk) & "  x" & fontDict(fk) & marker & vbCrLf
    Next fk

    msg = msg & vbCrLf & "Font sizes (" & sizeDict.Count & "):" & vbCrLf & "  "
    Dim sk As Variant
    For Each sk In sizeDict.keys
        msg = msg & CStr(sk) & "pt  "
    Next sk

    If sizeDict.Count > 8 Then
        msg = msg & vbCrLf & vbCrLf & "** " & sizeDict.Count & " distinct sizes — consider consolidating"
        warnings = warnings + 1
    End If

    CheckFonts = Array(msg, warnings, sizeDict.Count)
End Function

' ============================================================
' Font Scanning (shared by AuditFonts and CheckFonts)
' ============================================================

Private Function AuditFonts() As Collection
    Dim result As New Collection

    Dim safeDict As Object: Set safeDict = CreateObject("Scripting.Dictionary")
    Dim safeFonts As Variant
    safeFonts = Array("Calibri", "Calibri Light", "Arial", "Segoe UI", _
        "Times New Roman", "Verdana", "Tahoma", "Consolas", "Courier New")
    Dim sf As Variant
    For Each sf In safeFonts
        safeDict(CStr(sf)) = True
    Next sf

    Dim fontDict As Object: Set fontDict = CreateObject("Scripting.Dictionary")
    Dim sizeDict As Object: Set sizeDict = CreateObject("Scripting.Dictionary")

    Dim sld As Slide
    Dim shp As Shape
    For Each sld In ActivePresentation.Slides
        For Each shp In sld.Shapes
            ScanShapeFonts shp, sld.SlideIndex, fontDict, sizeDict
        Next shp
    Next sld

    Dim fk As Variant
    For Each fk In fontDict.keys
        If Not safeDict.Exists(CStr(fk)) Then
            result.Add Array("FONT", 0, "Non-standard font: " & CStr(fk) & " (x" & fontDict(fk) & ")")
        End If
    Next fk

    If sizeDict.Count > 8 Then
        result.Add Array("FONT", 0, sizeDict.Count & " distinct font sizes — consider consolidating")
    End If

    Set AuditFonts = result
End Function

Private Sub ScanShapeFonts(ByVal shp As Shape, ByVal slideNum As Long, _
    ByRef fontDict As Object, ByRef sizeDict As Object)
    On Error Resume Next

    If shp.HasTextFrame Then
        If shp.TextFrame.HasText Then
            Dim k As Long
            For k = 1 To shp.TextFrame.TextRange.Runs.Count
                Dim run As TextRange: Set run = shp.TextFrame.TextRange.Runs(k)
                Dim fn As String: fn = run.Font.Name
                Dim fs As Single: fs = run.Font.Size
                If Err.Number = 0 And Len(fn) > 0 Then
                    If fontDict.Exists(fn) Then fontDict(fn) = fontDict(fn) + 1 Else fontDict.Add fn, 1
                    Dim sKey As String: sKey = CStr(fs)
                    If Not sizeDict.Exists(sKey) Then sizeDict.Add sKey, True
                End If
                Err.Clear
            Next k
        End If
    End If

    ' Tables
    If MCore.IsTable(shp) Then
        Dim tbl As Table: Set tbl = shp.Table
        If Not tbl Is Nothing Then
            Dim r As Long, c As Long
            For r = 1 To tbl.Rows.Count
                For c = 1 To tbl.Columns.Count
                    Dim tblCell As Cell: Set tblCell = tbl.Cell(r, c)
                    If Err.Number = 0 Then
                        ScanShapeFonts tblCell.Shape, slideNum, fontDict, sizeDict
                    End If
                    Err.Clear
                Next c
            Next r
        End If
    End If

    Err.Clear
    On Error GoTo 0
End Sub

' ============================================================
' Fix All Fonts — replace every non-standard font with target
' ============================================================

Public Function FixAllFonts(Optional ByVal targetFont As String = "Calibri") As Variant
    ' Returns Array(reportText, fixedCount)
    Dim safeFontDict As Object: Set safeFontDict = CreateObject("Scripting.Dictionary")
    Dim safeFonts As Variant
    safeFonts = Array("Calibri", "Calibri Light", "Arial", "Segoe UI", _
        "Times New Roman", "Verdana", "Tahoma", "Consolas", "Courier New")
    Dim sf As Variant
    For Each sf In safeFonts
        safeFontDict(CStr(sf)) = True
    Next sf

    Dim fixed As Long: fixed = 0
    Dim fontsBefore As Object: Set fontsBefore = CreateObject("Scripting.Dictionary")

    Dim sld As Slide
    Dim shp As Shape
    For Each sld In ActivePresentation.Slides
        For Each shp In sld.Shapes
            fixed = fixed + FixShapeFonts(shp, safeFontDict, targetFont, fontsBefore)
        Next shp
    Next sld

    Dim msg As String
    msg = "FIX ALL FONTS" & vbCrLf
    msg = msg & "Target font: " & targetFont & vbCrLf
    msg = msg & "Instances fixed: " & fixed & vbCrLf
    If fontsBefore.Count > 0 Then
        msg = msg & vbCrLf & "Fonts replaced:" & vbCrLf
        Dim fk As Variant
        For Each fk In fontsBefore.keys
            msg = msg & "  " & CStr(fk) & "  (x" & fontsBefore(fk) & ")" & vbCrLf
        Next fk
    End If

    FixAllFonts = Array(msg, fixed)
End Function

Private Function FixShapeFonts(ByVal shp As Shape, ByRef safeDict As Object, _
    ByVal targetFont As String, ByRef fontsBefore As Object) As Long
    Dim fixed As Long: fixed = 0
    On Error Resume Next

    If shp.HasTextFrame Then
        If shp.TextFrame.HasText Then
            Dim k As Long
            For k = 1 To shp.TextFrame.TextRange.Runs.Count
                Dim run As TextRange: Set run = shp.TextFrame.TextRange.Runs(k)
                Dim fn As String: fn = run.Font.Name
                If Err.Number = 0 And Len(fn) > 0 Then
                    If Not safeDict.Exists(fn) Then
                        run.Font.Name = targetFont
                        If Err.Number = 0 Then
                            fixed = fixed + 1
                            If fontsBefore.Exists(fn) Then fontsBefore(fn) = fontsBefore(fn) + 1 Else fontsBefore.Add fn, 1
                        End If
                        Err.Clear
                    End If
                End If
                Err.Clear
            Next k
        End If
    End If

    ' Tables
    If MCore.IsTable(shp) Then
        Dim tbl As Table: Set tbl = shp.Table
        If Not tbl Is Nothing Then
            Dim r As Long, c As Long
            For r = 1 To tbl.Rows.Count
                For c = 1 To tbl.Columns.Count
                    Dim tblCell As Cell: Set tblCell = tbl.Cell(r, c)
                    If Err.Number = 0 Then
                        fixed = fixed + FixShapeFonts(tblCell.Shape, safeDict, targetFont, fontsBefore)
                    End If
                    Err.Clear
                Next c
            Next r
        End If
    End If

    Err.Clear
    On Error GoTo 0
    FixShapeFonts = fixed
End Function

' ============================================================
' Boundary Check — find shapes extending beyond slide edges
' ============================================================

Public Function CheckBoundary() As Variant
    ' Returns Array(reportText, issueCount)
    Dim slideW As Single: slideW = ActivePresentation.PageSetup.SlideWidth
    Dim slideH As Single: slideH = ActivePresentation.PageSetup.SlideHeight

    Dim issues As Long: issues = 0
    Dim msg As String
    msg = "BOUNDARY CHECK" & vbCrLf
    msg = msg & "Slide: " & Format(MCore.PtToCm(slideW), "0.0") & " x " & _
        Format(MCore.PtToCm(slideH), "0.0") & " cm" & vbCrLf
    msg = msg & String(36, "-") & vbCrLf

    Dim sld As Slide
    Dim shp As Shape
    For Each sld In ActivePresentation.Slides
        For Each shp In sld.Shapes
            On Error Resume Next
            Dim l As Single: l = shp.Left
            Dim t As Single: t = shp.Top
            Dim r As Single: r = shp.Left + shp.Width
            Dim b As Single: b = shp.Top + shp.Height
            If Err.Number = 0 Then
                Dim oob As String: oob = ""
                If l < -1 Then oob = oob & "LEFT "
                If t < -1 Then oob = oob & "TOP "
                If r > slideW + 1 Then oob = oob & "RIGHT "
                If b > slideH + 1 Then oob = oob & "BOTTOM "
                If Len(oob) > 0 Then
                    issues = issues + 1
                    msg = msg & "Slide " & sld.SlideIndex & ": " & shp.Name & _
                        "  [" & Trim(oob) & "]" & vbCrLf
                End If
            End If
            Err.Clear
            On Error GoTo 0
        Next shp
    Next sld

    If issues = 0 Then
        msg = msg & "All shapes within slide boundaries."
    Else
        msg = msg & vbCrLf & issues & " shape(s) outside slide edges."
    End If

    CheckBoundary = Array(msg, issues)
End Function

' ============================================================
' Strip Animations — remove all effects from every slide
' ============================================================

Public Function RemoveAllAnimations() As Long
    ' Use On Error Resume Next throughout — avoids GoTo handler interacting
    ' with the inner function's error context after it returns.
    Dim total As Long: total = 0
    Dim sld As Slide
    On Error Resume Next
    For Each sld In ActivePresentation.Slides
        Err.Clear
        total = total + RemoveSlideAnimations(sld)
    Next sld
    On Error GoTo 0
    RemoveAllAnimations = total
End Function

Private Function RemoveSlideAnimations(ByVal sld As Slide) As Long
    ' Delete all items in the main animation sequence (entrance, exit,
    ' emphasis, motion path). Iterate backwards to avoid index shifts.
    ' Stay under On Error Resume Next — never call On Error GoTo 0 here
    ' so no error state can leak back to the caller.
    Dim cnt As Long: cnt = 0
    On Error Resume Next

    Dim mainCnt As Long: mainCnt = sld.TimeLine.MainSequence.Count
    If Err.Number <> 0 Then Err.Clear: RemoveSlideAnimations = 0: Exit Function

    cnt = mainCnt
    Dim j As Long
    For j = mainCnt To 1 Step -1
        sld.TimeLine.MainSequence.Item(j).Delete
        Err.Clear
    Next j

    RemoveSlideAnimations = cnt
    ' Note: intentionally no On Error GoTo 0 — keeps Resume Next active
    '       until the function exits, preventing leakage to caller.
End Function

' ============================================================
' Accessibility Check — alt text and small font detection
' ============================================================

Public Function CheckAccessibility() As Variant
    ' Returns Array(reportText, issueCount)
    Dim issues As Long: issues = 0
    Dim msg As String
    msg = "ACCESSIBILITY CHECK" & vbCrLf
    msg = msg & String(36, "-") & vbCrLf

    Dim sld As Slide
    Dim shp As Shape
    For Each sld In ActivePresentation.Slides
        For Each shp In sld.Shapes
            On Error Resume Next

            ' Pictures missing alt text
            Dim isPic As Boolean: isPic = MPicture.IsPicture(shp)
            Err.Clear
            If isPic Then
                Dim altText As String: altText = ""
                altText = shp.AlternativeText
                If Err.Number = 0 Then
                    If Len(Trim(altText)) = 0 Then
                        issues = issues + 1
                        msg = msg & "Slide " & sld.SlideIndex & ": [" & shp.Name & _
                            "] image missing alt text" & vbCrLf
                    End If
                End If
                Err.Clear
            End If

            ' Text runs smaller than 12pt
            If shp.HasTextFrame Then
                If shp.TextFrame.HasText Then
                    Dim k As Long
                    For k = 1 To shp.TextFrame.TextRange.Runs.Count
                        Dim run As TextRange: Set run = shp.TextFrame.TextRange.Runs(k)
                        Dim fs As Single: fs = run.Font.Size
                        If Err.Number = 0 And fs > 0 And fs < 12 Then
                            issues = issues + 1
                            msg = msg & "Slide " & sld.SlideIndex & ": [" & shp.Name & _
                                "] font size " & fs & "pt (< 12pt)" & vbCrLf
                        End If
                        Err.Clear
                    Next k
                End If
            End If

            Err.Clear
            On Error GoTo 0
        Next shp
    Next sld

    If issues = 0 Then
        msg = msg & "No accessibility issues found."
    Else
        msg = msg & vbCrLf & issues & " issue(s) found."
    End If

    CheckAccessibility = Array(msg, issues)
End Function
