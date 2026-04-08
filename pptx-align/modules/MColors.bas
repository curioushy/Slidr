Attribute VB_Name = "MColors"
Option Explicit

' ============================================================
' MColors.bas — Color Extraction, Audit & Outlier Fixer
' ============================================================

' Audit results — populated by RunColorAudit, read by UI
Private mThemeColors As Collection   ' Collection of Array(role, hexStr, rgbLong)
Private mAllColors As Collection     ' Collection of Array(hex, channel, slideNum, shapeID, label)
Private mOutliers As Collection      ' Collection of Array(hex, count, nearestThemeHex, nearestThemeRGB, delta, instances)

Private Const DEFAULT_DELTA As Long = 30

' ============================================================
' Public API
' ============================================================

Public Sub RunColorAudit(Optional ByVal deltaThreshold As Long = 0)
    If deltaThreshold <= 0 Then deltaThreshold = DEFAULT_DELTA

    ' Clear any stale error state from a previous run
    On Error GoTo 0
    Err.Clear

    Set mThemeColors = GetThemeColors(ActivePresentation)
    Set mAllColors = New Collection

    Dim sld As Slide
    Dim slideColors As Collection
    Dim c As Variant
    For Each sld In ActivePresentation.Slides
        Set slideColors = ScanSlideColors(sld)
        For Each c In slideColors
            mAllColors.Add c
        Next c
    Next sld

    Set mOutliers = FindOutliers(mAllColors, mThemeColors, deltaThreshold)
End Sub

Public Function GetThemeColorList() As Collection
    If mThemeColors Is Nothing Then Set mThemeColors = New Collection
    Set GetThemeColorList = mThemeColors
End Function

Public Function GetOutlierList() As Collection
    If mOutliers Is Nothing Then Set mOutliers = New Collection
    Set GetOutlierList = mOutliers
End Function

Public Function GetColorCount() As Long
    If mAllColors Is Nothing Then GetColorCount = 0 Else GetColorCount = mAllColors.Count
End Function

Public Function GetUniqueColorSummary() As Collection
    ' Returns Collection of Array(hex, count) sorted by count desc
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    Dim c As Variant
    If Not mAllColors Is Nothing Then
        For Each c In mAllColors
            Dim h As String: h = CStr(c(0))
            If dict.Exists(h) Then
                dict(h) = dict(h) + 1
            Else
                dict.Add h, 1
            End If
        Next c
    End If

    ' Convert to sorted collection (simple insertion sort by count desc)
    Dim result As New Collection
    If dict.Count = 0 Then Set GetUniqueColorSummary = result: Exit Function
    Dim keys As Variant: keys = dict.keys
    Dim vals As Variant: vals = dict.Items
    Dim i As Long, j As Long, maxIdx As Long
    Dim tmpK As String, tmpV As Long
    For i = LBound(keys) To UBound(keys) - 1
        maxIdx = i
        For j = i + 1 To UBound(keys)
            If vals(j) > vals(maxIdx) Then maxIdx = j
        Next j
        If maxIdx <> i Then
            tmpK = keys(i): keys(i) = keys(maxIdx): keys(maxIdx) = tmpK
            tmpV = vals(i): vals(i) = vals(maxIdx): vals(maxIdx) = tmpV
        End If
    Next i
    For i = LBound(keys) To UBound(keys)
        result.Add Array(keys(i), vals(i))
    Next i
    Set GetUniqueColorSummary = result
End Function

' ============================================================
' Theme Color Extraction
' ============================================================

Private Function GetThemeColors(ByVal pres As Presentation) As Collection
    Dim result As New Collection
    On Error Resume Next
    Dim scheme As ThemeColorScheme
    Set scheme = pres.SlideMaster.Theme.ThemeColorScheme
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        Set GetThemeColors = result
        Exit Function
    End If
    On Error GoTo 0

    Dim roles As Variant
    roles = Array("dk1", "dk2", "lt1", "lt2", "accent1", "accent2", _
                  "accent3", "accent4", "accent5", "accent6")
    ' ThemeColorScheme indices: msoThemeColorDark1=1, Dark2=2, Light1=3, Light2=4, Accent1=5..Accent6=10
    Dim indices As Variant
    indices = Array(1, 2, 3, 4, 5, 6, 7, 8, 9, 10)

    Dim i As Long
    For i = LBound(roles) To UBound(roles)
        On Error Resume Next
        Dim rgbVal As Long
        rgbVal = scheme.Colors(CLng(indices(i))).RGB
        If Err.Number = 0 Then
            Dim hexStr As String
            hexStr = MCore.RGBToHex(rgbVal And &HFF, (rgbVal \ &H100) And &HFF, (rgbVal \ &H10000) And &HFF)
            result.Add Array(roles(i), hexStr, rgbVal)
        End If
        Err.Clear
        On Error GoTo 0
    Next i

    Set GetThemeColors = result
End Function

' ============================================================
' Slide Color Scanning
' ============================================================

Private Function ScanSlideColors(ByVal sld As Slide) As Collection
    Dim result As New Collection
    Dim shp As Shape
    For Each shp In sld.Shapes
        ScanShape shp, sld.SlideIndex, result
    Next shp
    Set ScanSlideColors = result
End Function

Private Sub ScanShape(ByVal shp As Shape, ByVal slideNum As Long, ByRef result As Collection)
    Dim sid As Long, sName As String
    On Error Resume Next
    sid = shp.Id
    sName = shp.Name
    If Err.Number <> 0 Then Err.Clear: Exit Sub
    On Error GoTo 0

    ' Fill color (solid fills only)
    On Error Resume Next
    If shp.Fill.Type = msoFillSolid Then
        Dim fillRGB As Long: fillRGB = shp.Fill.ForeColor.RGB
        If Err.Number = 0 Then
            result.Add Array(RGBToHexStr(fillRGB), "fill", slideNum, sid, sName)
        End If
    End If
    Err.Clear
    On Error GoTo 0

    ' Border/line color
    On Error Resume Next
    If shp.Line.Visible = msoTrue Then
        Dim lineRGB As Long: lineRGB = shp.Line.ForeColor.RGB
        If Err.Number = 0 Then
            result.Add Array(RGBToHexStr(lineRGB), "border", slideNum, sid, sName)
        End If
    End If
    Err.Clear
    On Error GoTo 0

    ' Text colors
    On Error Resume Next
    If shp.HasTextFrame Then
        If shp.TextFrame.HasText Then
            Dim tr As TextRange
            Set tr = shp.TextFrame.TextRange
            Dim run As TextRange
            Dim k As Long
            For k = 1 To tr.Runs.Count
                Set run = tr.Runs(k)
                Dim fontRGB As Long: fontRGB = run.Font.Color.RGB
                If Err.Number = 0 Then
                    result.Add Array(RGBToHexStr(fontRGB), "text", slideNum, sid, sName)
                End If
                Err.Clear
            Next k
        End If
    End If
    Err.Clear
    On Error GoTo 0

    ' Table cell colors
    If MCore.IsTable(shp) Then
        ScanTableColors shp, slideNum, result
    End If
End Sub

Private Sub ScanTableColors(ByVal shp As Shape, ByVal slideNum As Long, ByRef result As Collection)
    On Error Resume Next
    Dim tbl As Table: Set tbl = shp.Table
    If Err.Number <> 0 Or tbl Is Nothing Then Err.Clear: Exit Sub
    On Error GoTo 0

    Dim sid As Long: sid = shp.Id
    Dim sName As String: sName = shp.Name
    Dim r As Long, c As Long

    For r = 1 To tbl.Rows.Count
        For c = 1 To tbl.Columns.Count
            On Error Resume Next
            Dim tblCell As cell: Set tblCell = tbl.cell(r, c)
            If Err.Number = 0 Then
                ' Cell fill
                If tblCell.Shape.Fill.Type = msoFillSolid Then
                    Dim cFill As Long: cFill = tblCell.Shape.Fill.ForeColor.RGB
                    If Err.Number = 0 Then
                        result.Add Array(RGBToHexStr(cFill), "cell-fill", slideNum, sid, _
                            sName & ".R" & r & "C" & c)
                    End If
                End If
                Err.Clear
                ' Cell text
                If tblCell.Shape.HasTextFrame Then
                    If tblCell.Shape.TextFrame.HasText Then
                        Dim ctr As TextRange: Set ctr = tblCell.Shape.TextFrame.TextRange
                        Dim ck As Long
                        For ck = 1 To ctr.Runs.Count
                            Dim cFont As Long: cFont = ctr.Runs(ck).Font.Color.RGB
                            If Err.Number = 0 Then
                                result.Add Array(RGBToHexStr(cFont), "cell-text", slideNum, sid, _
                                    sName & ".R" & r & "C" & c)
                            End If
                            Err.Clear
                        Next ck
                    End If
                End If
            End If
            Err.Clear
            On Error GoTo 0
        Next c
    Next r
End Sub

Private Function RGBToHexStr(ByVal rgb As Long) As String
    RGBToHexStr = MCore.RGBToHex(rgb And &HFF, (rgb \ &H100) And &HFF, (rgb \ &H10000) And &HFF)
End Function

' ============================================================
' Outlier Detection
' ============================================================

Private Function FindOutliers(ByVal colors As Collection, ByVal themeColors As Collection, _
    ByVal deltaThreshold As Long) As Collection
    Dim result As New Collection
    Err.Clear
    If themeColors.Count = 0 Then Set FindOutliers = result: Exit Function

    ' Build set of theme hex values for quick lookup
    Dim themeHexDict As Object: Set themeHexDict = CreateObject("Scripting.Dictionary")
    Dim tc As Variant
    For Each tc In themeColors
        themeHexDict(CStr(tc(1))) = True
    Next tc

    ' Group non-theme colors with their instances
    Dim colorDict As Object: Set colorDict = CreateObject("Scripting.Dictionary")
    Dim instanceDict As Object: Set instanceDict = CreateObject("Scripting.Dictionary")
    Dim inst As Collection
    Dim cv As Variant
    For Each cv In colors
        Dim h As String: h = CStr(cv(0))
        If Not themeHexDict.Exists(h) Then
            If colorDict.Exists(h) Then
                colorDict(h) = colorDict(h) + 1
                instanceDict(h).Add cv
            Else
                colorDict.Add h, 1
                Set inst = New Collection   ' explicit New each time — not Dim As New
                inst.Add cv
                Set instanceDict(h) = inst
            End If
        End If
    Next cv

    ' Check each non-theme color against themes
    Dim hexKey As Variant
    For Each hexKey In colorDict.keys
        Dim hexStr As String: hexStr = CStr(hexKey)
        Dim r1 As Long, g1 As Long, b1 As Long
        MCore.HexToRGB hexStr, r1, g1, b1
        Dim testRGB As Long: testRGB = RGB(r1, g1, b1)

        Dim bestDelta As Long: bestDelta = 999
        Dim bestThemeHex As String: bestThemeHex = ""
        Dim bestThemeRGB As Long: bestThemeRGB = 0

        For Each tc In themeColors
            Dim d As Long: d = MCore.ColorDistance(testRGB, CLng(tc(2)))
            If d < bestDelta Then
                bestDelta = d
                bestThemeHex = CStr(tc(1))
                bestThemeRGB = CLng(tc(2))
            End If
        Next tc

        If bestDelta > 0 And bestDelta <= deltaThreshold Then
            result.Add Array(hexStr, colorDict(hexStr), bestThemeHex, bestThemeRGB, _
                bestDelta, instanceDict(hexStr))
        End If
    Next hexKey

    Set FindOutliers = result
End Function

' ============================================================
' Outlier Fixer
' ============================================================

Public Sub FixOutlier(ByVal idx As Long)
    ' Fixes outlier at index idx (1-based) in mOutliers
    If mOutliers Is Nothing Or idx < 1 Or idx > mOutliers.Count Then Exit Sub

    Dim outlier As Variant: outlier = mOutliers(idx)
    Dim replacementRGB As Long: replacementRGB = CLng(outlier(3))
    Dim instances As Collection: Set instances = outlier(5)

    Dim states As New Collection
    Dim inst As Variant
    For Each inst In instances
        Dim sld As Slide
        On Error Resume Next
        Set sld = ActivePresentation.Slides(CLng(inst(2)))
        If Err.Number <> 0 Then Err.Clear: GoTo NextInst
        On Error GoTo 0

        Dim shp As Shape: Set shp = Nothing
        Dim i As Long
        For i = 1 To sld.Shapes.Count
            On Error Resume Next
            If sld.Shapes(i).Id = CLng(inst(3)) Then Set shp = sld.Shapes(i)
            On Error GoTo 0
            If Not shp Is Nothing Then Exit For
        Next i
        If shp Is Nothing Then GoTo NextInst

        states.Add MCore.CaptureShapeState(shp)

        Dim channel As String: channel = CStr(inst(1))
        On Error Resume Next
        Select Case channel
            Case "fill"
                shp.Fill.ForeColor.RGB = replacementRGB
            Case "border"
                shp.Line.ForeColor.RGB = replacementRGB
            Case "text"
                If shp.HasTextFrame Then
                    If shp.TextFrame.HasText Then
                        Dim hexOld As String: hexOld = CStr(inst(0))
                        Dim rOld As Long, gOld As Long, bOld As Long
                        MCore.HexToRGB hexOld, rOld, gOld, bOld
                        Dim oldRGB As Long: oldRGB = RGB(rOld, gOld, bOld)
                        Dim run As TextRange
                        Dim k As Long
                        For k = 1 To shp.TextFrame.TextRange.Runs.Count
                            Set run = shp.TextFrame.TextRange.Runs(k)
                            If run.Font.Color.RGB = oldRGB Then
                                run.Font.Color.RGB = replacementRGB
                            End If
                        Next k
                    End If
                End If
            Case "cell-fill", "cell-text"
                ' Table cell fixes require re-scanning — complex, skip for now
        End Select
        Err.Clear
        On Error GoTo 0
NextInst:
    Next inst

    If states.Count > 0 Then
        MCore.PushUndo "color-fix", "Fix color " & CStr(outlier(0)) & " -> " & CStr(outlier(2)), states
    End If
End Sub

Public Sub FixAllOutliers()
    If mOutliers Is Nothing Then Exit Sub
    Dim i As Long
    For i = 1 To mOutliers.Count
        FixOutlier i
    Next i
End Sub

' ============================================================
' Replace Color — deck-wide exact-match swap
' ============================================================

Public Function ReplaceColor() As Long
    On Error GoTo Err1

    ' Run audit to gather current deck colors for reference
    RunColorAudit
    Dim summary As Collection: Set summary = GetUniqueColorSummary()

    Dim colorList As String: colorList = ""
    Dim maxShow As Long: maxShow = summary.Count
    If maxShow > 20 Then maxShow = 20
    Dim i As Long
    For i = 1 To maxShow
        colorList = colorList & "  " & CStr(summary(i)(0)) & "  x" & CStr(summary(i)(1)) & vbCrLf
    Next i

    Dim fromHex As String
    fromHex = InputBox("Replace this color (RRGGBB hex):" & vbCrLf & vbCrLf & _
        "Colors in deck:" & vbCrLf & colorList, "Replace Color", "")
    If Len(Trim(fromHex)) = 0 Then Exit Function

    Dim toHex As String
    toHex = InputBox("Replace with (RRGGBB hex):", "Replace Color", "")
    If Len(Trim(toHex)) = 0 Then Exit Function

    fromHex = UCase(Trim(fromHex))
    toHex   = UCase(Trim(toHex))

    If Len(fromHex) <> 6 Or Len(toHex) <> 6 Then
        MsgBox "Enter 6-character hex codes (e.g. FF0000 for red).", vbInformation
        ReplaceColor = 0
        Exit Function
    End If

    Dim r1 As Long, g1 As Long, b1 As Long
    Dim r2 As Long, g2 As Long, b2 As Long
    MCore.HexToRGB fromHex, r1, g1, b1
    MCore.HexToRGB toHex,   r2, g2, b2
    Dim fromRGB As Long: fromRGB = RGB(r1, g1, b1)
    Dim toRGB As Long:   toRGB   = RGB(r2, g2, b2)

    Dim replaced As Long: replaced = 0
    Dim sld As Slide
    Dim shp As Shape
    For Each sld In ActivePresentation.Slides
        For Each shp In sld.Shapes
            replaced = replaced + ReplaceColorInShape(shp, fromRGB, toRGB)
        Next shp
    Next sld

    ReplaceColor = replaced
    Exit Function
Err1:
    MsgBox "Replace color error: " & Err.Description, vbExclamation
    ReplaceColor = 0
End Function

Private Function ReplaceColorInShape(ByVal shp As Shape, ByVal fromRGB As Long, _
    ByVal toRGB As Long) As Long
    Dim replaced As Long: replaced = 0
    On Error Resume Next

    ' Solid fill
    If shp.Fill.Type = msoFillSolid Then
        If shp.Fill.ForeColor.RGB = fromRGB Then
            shp.Fill.ForeColor.RGB = toRGB
            If Err.Number = 0 Then replaced = replaced + 1
        End If
        Err.Clear
    End If

    ' Border / line
    If shp.Line.Visible = msoTrue Then
        If shp.Line.ForeColor.RGB = fromRGB Then
            shp.Line.ForeColor.RGB = toRGB
            If Err.Number = 0 Then replaced = replaced + 1
        End If
        Err.Clear
    End If

    ' Text runs
    If shp.HasTextFrame Then
        If shp.TextFrame.HasText Then
            Dim k As Long
            For k = 1 To shp.TextFrame.TextRange.Runs.Count
                Dim run As TextRange: Set run = shp.TextFrame.TextRange.Runs(k)
                If run.Font.Color.RGB = fromRGB Then
                    run.Font.Color.RGB = toRGB
                    If Err.Number = 0 Then replaced = replaced + 1
                End If
                Err.Clear
            Next k
        End If
    End If

    ' Table cells (recursive)
    If MCore.IsTable(shp) Then
        Dim tbl As Table: Set tbl = shp.Table
        Dim r As Long, c As Long
        For r = 1 To tbl.Rows.Count
            For c = 1 To tbl.Columns.Count
                replaced = replaced + ReplaceColorInShape(tbl.Cell(r, c).Shape, fromRGB, toRGB)
                Err.Clear
            Next c
        Next r
    End If

    Err.Clear
    On Error GoTo 0
    ReplaceColorInShape = replaced
End Function
