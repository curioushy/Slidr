Attribute VB_Name = "MStyles"
Option Explicit

' ============================================================
' MStyles.bas — Style System
' ============================================================
' Styles stored in CustomDocumentProperties as pipe-delimited strings.
' Property name format: PPTXA_TXT_<id>, PPTXA_SHP_<id>, PPTXA_PAR_<id>
' Shape.Tags track which styles are applied to each shape.

Private Const PREFIX_TXT As String = "PPTXA_TXT_"
Private Const PREFIX_SHP As String = "PPTXA_SHP_"
Private Const PREFIX_PAR As String = "PPTXA_PAR_"
Private Const PREFIX_TBL As String = "PPTXA_TBL_"

' ============================================================
' Initialize Default Styles
' ============================================================

Public Sub InitDefaultStyles()
    ' Only writes if properties don't already exist
    SafeAddProp PREFIX_TXT & "slide-title", "Calibri Light|22|0|#1A202C|-0.7"
    SafeAddProp PREFIX_TXT & "section-header", "Calibri|16|1|#1E3A5F|0"
    SafeAddProp PREFIX_TXT & "body-default", "Calibri|11|0|#4A5568|0"
    SafeAddProp PREFIX_TXT & "caption", "Calibri|8|0|#95A5A6|0.5"
    SafeAddProp PREFIX_TXT & "kpi-large", "Calibri Light|36|0|#1E3A5F|-1.4"
    SafeAddProp PREFIX_TXT & "kpi-label", "Calibri|9|1|#95A5A6|0.7"
    SafeAddProp PREFIX_TXT & "table-header", "Calibri|10|1|#FFFFFF|0.5"
    SafeAddProp PREFIX_TXT & "table-body", "Calibri|10|0|#2D3436|0"

    SafeAddProp PREFIX_SHP & "accent-bar", "#C0392B|none|0|0"
    SafeAddProp PREFIX_SHP & "card", "#FFFFFF|#E2E8F0|1|0.1"
    SafeAddProp PREFIX_SHP & "footer", "#5D6D7E|none|0|0"
    SafeAddProp PREFIX_SHP & "table-header-dark", "#1E3A5F|#16304D|1|0"
    SafeAddProp PREFIX_SHP & "highlight-box", "#FEF9E7|#F1C40F|1.5|0.08"

    SafeAddProp PREFIX_PAR & "title", "1.15|0|6|left|0"
    SafeAddProp PREFIX_PAR & "body", "1.4|0|4|left|0"
    SafeAddProp PREFIX_PAR & "bullet-l1", "1.35|2|2|left|18"
    SafeAddProp PREFIX_PAR & "bullet-l2", "1.35|1|1|left|36"
    SafeAddProp PREFIX_PAR & "centered", "1.2|0|0|center|0"
    SafeAddProp PREFIX_PAR & "right-number", "1.2|0|0|right|0"

    ' Table styles: hdrFill|hdrText|hdrFont|hdrSize|hdrBold|hdrAlign|bodyFill|bodyText|bodyFont|bodySize|bodyBold|bodyAlign|altFill|banded|borderWt|borderClr
    SafeAddProp PREFIX_TBL & "corporate-dark", _
        "#1E3A5F|#FFFFFF|Calibri|10|1|center|#FFFFFF|#2D3436|Calibri|10|0|left|#F0F4F8|1|0.5|#D5D8DC"
    SafeAddProp PREFIX_TBL & "minimal-gray", _
        "#F2F3F4|#2D3436|Calibri|10|1|left|#FFFFFF|#4A5568|Calibri|10|0|left|none|0|0.5|#E5E7EB"
    SafeAddProp PREFIX_TBL & "accent-blue", _
        "#2980B9|#FFFFFF|Calibri|10|1|center|#FFFFFF|#2D3436|Calibri|10|0|left|#EBF5FB|1|0.5|#AED6F1"
    SafeAddProp PREFIX_TBL & "dark-charcoal", _
        "#2D3436|#FFFFFF|Calibri|10|1|center|#FFFFFF|#2D3436|Calibri|10|0|left|#F5F6FA|1|0.5|#DFE6E9"
    SafeAddProp PREFIX_TBL & "green-accent", _
        "#27AE60|#FFFFFF|Calibri|10|1|center|#FFFFFF|#2D3436|Calibri|10|0|left|#EAFAF1|1|0.5|#A9DFBF"
    SafeAddProp PREFIX_TBL & "warm-earth", _
        "#935116|#FFFFFF|Calibri|10|1|center|#FDF2E9|#6E2C00|Calibri|10|0|left|#FDEBD0|1|0.5|#E6B980"
    SafeAddProp PREFIX_TBL & "high-contrast", _
        "#000000|#FFFFFF|Calibri|10|1|center|#FFFFFF|#000000|Calibri|10|0|left|#F2F2F2|1|1|#000000"
    SafeAddProp PREFIX_TBL & "clean-white", _
        "#FFFFFF|#1A202C|Calibri|11|1|left|#FFFFFF|#4A5568|Calibri|10|0|left|none|0|0.75|#CBD5E0"
    SafeAddProp PREFIX_TBL & "no-header", _
        "#FFFFFF|#2D3436|Calibri|10|0|left|#FFFFFF|#2D3436|Calibri|10|0|left|#F8F9FA|1|0.5|#DEE2E6"
    SafeAddProp PREFIX_TBL & "red-accent", _
        "#C0392B|#FFFFFF|Calibri|10|1|center|#FFFFFF|#2D3436|Calibri|10|0|left|#FDEDEC|1|0.5|#F5B7B1"
End Sub

Private Sub SafeAddProp(ByVal propName As String, ByVal propValue As String)
    On Error Resume Next
    Dim existing As String
    existing = ActivePresentation.CustomDocumentProperties(propName).Value
    If Err.Number <> 0 Then
        Err.Clear
        ActivePresentation.CustomDocumentProperties.Add propName, False, msoPropertyTypeString, propValue
    End If
    On Error GoTo 0
End Sub

' ============================================================
' Hardcoded defaults (fallback when CustomDocumentProperties unavailable)
' ============================================================

Private Function BuiltinTXT(ByVal styleID As String) As String
    Select Case styleID
        Case "slide-title":    BuiltinTXT = "Calibri Light|22|0|#1A202C|-0.7"
        Case "section-header": BuiltinTXT = "Calibri|16|1|#1E3A5F|0"
        Case "body-default":   BuiltinTXT = "Calibri|11|0|#4A5568|0"
        Case "caption":        BuiltinTXT = "Calibri|8|0|#95A5A6|0.5"
        Case "kpi-large":      BuiltinTXT = "Calibri Light|36|0|#1E3A5F|-1.4"
        Case "kpi-label":      BuiltinTXT = "Calibri|9|1|#95A5A6|0.7"
        Case "table-header":   BuiltinTXT = "Calibri|10|1|#FFFFFF|0.5"
        Case "table-body":     BuiltinTXT = "Calibri|10|0|#2D3436|0"
        Case Else:             BuiltinTXT = ""
    End Select
End Function

Private Function BuiltinSHP(ByVal styleID As String) As String
    Select Case styleID
        Case "accent-bar":        BuiltinSHP = "#C0392B|none|0|0"
        Case "card":              BuiltinSHP = "#FFFFFF|#E2E8F0|1|0.1"
        Case "footer":            BuiltinSHP = "#5D6D7E|none|0|0"
        Case "table-header-dark": BuiltinSHP = "#1E3A5F|#16304D|1|0"
        Case "highlight-box":     BuiltinSHP = "#FEF9E7|#F1C40F|1.5|0.08"
        Case Else:                BuiltinSHP = ""
    End Select
End Function

Private Function BuiltinPAR(ByVal styleID As String) As String
    Select Case styleID
        Case "title":        BuiltinPAR = "1.15|0|6|left|0"
        Case "body":         BuiltinPAR = "1.4|0|4|left|0"
        Case "bullet-l1":    BuiltinPAR = "1.35|2|2|left|18"
        Case "bullet-l2":    BuiltinPAR = "1.35|1|1|left|36"
        Case "centered":     BuiltinPAR = "1.2|0|0|center|0"
        Case "right-number": BuiltinPAR = "1.2|0|0|right|0"
        Case Else:           BuiltinPAR = ""
    End Select
End Function

Private Function BuiltinTBL(ByVal styleID As String) As String
    Select Case styleID
        Case "corporate-dark": BuiltinTBL = "#1E3A5F|#FFFFFF|Calibri|10|1|center|#FFFFFF|#2D3436|Calibri|10|0|left|#F0F4F8|1|0.5|#D5D8DC"
        Case "minimal-gray":   BuiltinTBL = "#F2F3F4|#2D3436|Calibri|10|1|left|#FFFFFF|#4A5568|Calibri|10|0|left|none|0|0.5|#E5E7EB"
        Case "accent-blue":    BuiltinTBL = "#2980B9|#FFFFFF|Calibri|10|1|center|#FFFFFF|#2D3436|Calibri|10|0|left|#EBF5FB|1|0.5|#AED6F1"
        Case "dark-charcoal":  BuiltinTBL = "#2D3436|#FFFFFF|Calibri|10|1|center|#FFFFFF|#2D3436|Calibri|10|0|left|#F5F6FA|1|0.5|#DFE6E9"
        Case "green-accent":   BuiltinTBL = "#27AE60|#FFFFFF|Calibri|10|1|center|#FFFFFF|#2D3436|Calibri|10|0|left|#EAFAF1|1|0.5|#A9DFBF"
        Case "warm-earth":     BuiltinTBL = "#935116|#FFFFFF|Calibri|10|1|center|#FDF2E9|#6E2C00|Calibri|10|0|left|#FDEBD0|1|0.5|#E6B980"
        Case "high-contrast":  BuiltinTBL = "#000000|#FFFFFF|Calibri|10|1|center|#FFFFFF|#000000|Calibri|10|0|left|#F2F2F2|1|1|#000000"
        Case "clean-white":    BuiltinTBL = "#FFFFFF|#1A202C|Calibri|11|1|left|#FFFFFF|#4A5568|Calibri|10|0|left|none|0|0.75|#CBD5E0"
        Case "no-header":      BuiltinTBL = "#FFFFFF|#2D3436|Calibri|10|0|left|#FFFFFF|#2D3436|Calibri|10|0|left|#F8F9FA|1|0.5|#DEE2E6"
        Case "red-accent":     BuiltinTBL = "#C0392B|#FFFFFF|Calibri|10|1|center|#FFFFFF|#2D3436|Calibri|10|0|left|#FDEDEC|1|0.5|#F5B7B1"
        Case Else:             BuiltinTBL = ""
    End Select
End Function

' ============================================================
' Read / Parse Styles
' ============================================================

Public Function GetTextStyle(ByVal styleID As String) As Variant
    ' Returns Array(fontFamily, fontSize, bold, colorHex, spacing) or Null
    ' Falls back to hardcoded builtin if not in CustomDocumentProperties
    Dim raw As String: raw = ReadProp(PREFIX_TXT & styleID)
    If Len(raw) = 0 Then raw = BuiltinTXT(styleID)
    If Len(raw) = 0 Then GetTextStyle = Null: Exit Function
    Dim parts As Variant: parts = Split(raw, "|")
    If UBound(parts) < 4 Then GetTextStyle = Null: Exit Function
    GetTextStyle = Array(parts(0), CSng(parts(1)), CLng(parts(2)), CStr(parts(3)), CSng(parts(4)))
End Function

Public Function GetShapeStyle(ByVal styleID As String) As Variant
    ' Returns Array(fillHex, borderHex, borderWidth, cornerRounding) or Null
    Dim raw As String: raw = ReadProp(PREFIX_SHP & styleID)
    If Len(raw) = 0 Then raw = BuiltinSHP(styleID)
    If Len(raw) = 0 Then GetShapeStyle = Null: Exit Function
    Dim parts As Variant: parts = Split(raw, "|")
    If UBound(parts) < 3 Then GetShapeStyle = Null: Exit Function
    GetShapeStyle = Array(CStr(parts(0)), CStr(parts(1)), CSng(parts(2)), CSng(parts(3)))
End Function

Public Function GetParagraphStyle(ByVal styleID As String) As Variant
    ' Returns Array(lineHeight, spaceBefore, spaceAfter, align, indent) or Null
    Dim raw As String: raw = ReadProp(PREFIX_PAR & styleID)
    If Len(raw) = 0 Then raw = BuiltinPAR(styleID)
    If Len(raw) = 0 Then GetParagraphStyle = Null: Exit Function
    Dim parts As Variant: parts = Split(raw, "|")
    If UBound(parts) < 4 Then GetParagraphStyle = Null: Exit Function
    GetParagraphStyle = Array(CSng(parts(0)), CSng(parts(1)), CSng(parts(2)), _
        CStr(parts(3)), CSng(parts(4)))
End Function

Private Function ReadProp(ByVal propName As String) As String
    On Error Resume Next
    ReadProp = ActivePresentation.CustomDocumentProperties(propName).Value
    If Err.Number <> 0 Then ReadProp = "": Err.Clear
    On Error GoTo 0
End Function

' ============================================================
' Apply Styles
' ============================================================

Public Sub ApplyTextStyle(ByVal shp As Shape, ByVal styleID As String)
    Dim style As Variant: style = GetTextStyle(styleID)
    If IsNull(style) Then MsgBox "Text style '" & styleID & "' not found.", vbExclamation: Exit Sub
    If Not shp.HasTextFrame Then MsgBox "Shape has no text frame.", vbInformation: Exit Sub

    Dim states As New Collection
    states.Add MCore.CaptureShapeState(shp)

    On Error Resume Next
    Dim tr As TextRange: Set tr = shp.TextFrame.TextRange
    tr.Font.Name = CStr(style(0))
    tr.Font.Size = CSng(style(1))
    tr.Font.Bold = IIf(CLng(style(2)) = 1, msoTrue, msoFalse)

    Dim r As Long, g As Long, b As Long
    MCore.HexToRGB CStr(style(3)), r, g, b
    tr.Font.Color.RGB = RGB(r, g, b)

    ' Font.Spacing lives on Font2 (via TextFrame2), not on Font (TextFrame)
    shp.TextFrame2.TextRange.Font.Spacing = CSng(style(4))
    On Error GoTo 0

    shp.Tags.Add "PPTXA_STYLE_TXT", styleID
    MCore.PushUndo "style-txt", "Apply text style: " & styleID, states
End Sub

Public Sub ApplyShapeStyle(ByVal shp As Shape, ByVal styleID As String)
    Dim style As Variant: style = GetShapeStyle(styleID)
    If IsNull(style) Then MsgBox "Shape style '" & styleID & "' not found.", vbExclamation: Exit Sub

    Dim states As New Collection
    states.Add MCore.CaptureShapeState(shp)

    On Error Resume Next
    ' Fill
    Dim fillHex As String: fillHex = CStr(style(0))
    Dim r As Long, g As Long, b As Long
    MCore.HexToRGB fillHex, r, g, b
    shp.Fill.Solid
    shp.Fill.ForeColor.RGB = RGB(r, g, b)

    ' Border
    Dim borderHex As String: borderHex = CStr(style(1))
    If LCase(borderHex) = "none" Then
        shp.Line.Visible = msoFalse
    Else
        shp.Line.Visible = msoTrue
        MCore.HexToRGB borderHex, r, g, b
        shp.Line.ForeColor.RGB = RGB(r, g, b)
        shp.Line.Weight = CSng(style(2))
    End If

    ' Corner rounding (only for rounded rectangles)
    Dim rounding As Single: rounding = CSng(style(3))
    If rounding > 0 Then
        If shp.AutoShapeType = msoShapeRoundedRectangle Then
            shp.Adjustments(1) = rounding
        End If
    End If
    On Error GoTo 0

    shp.Tags.Add "PPTXA_STYLE_SHP", styleID
    MCore.PushUndo "style-shp", "Apply shape style: " & styleID, states
End Sub

Public Sub ApplyParagraphStyle(ByVal shp As Shape, ByVal styleID As String)
    Dim style As Variant: style = GetParagraphStyle(styleID)
    If IsNull(style) Then MsgBox "Paragraph style '" & styleID & "' not found.", vbExclamation: Exit Sub
    If Not shp.HasTextFrame Then MsgBox "Shape has no text frame.", vbInformation: Exit Sub

    Dim states As New Collection
    states.Add MCore.CaptureShapeState(shp)

    On Error Resume Next
    Dim pf As ParagraphFormat
    Dim i As Long
    For i = 1 To shp.TextFrame.TextRange.Paragraphs.Count
        Set pf = shp.TextFrame.TextRange.Paragraphs(i).ParagraphFormat
        pf.LineRuleWithin = msoTrue
        pf.SpaceWithin = CSng(style(0))
        pf.SpaceBefore = CSng(style(1))
        pf.SpaceAfter = CSng(style(2))

        Select Case LCase(CStr(style(3)))
            Case "left":    pf.Alignment = ppAlignLeft
            Case "center":  pf.Alignment = ppAlignCenter
            Case "right":   pf.Alignment = ppAlignRight
            Case "justify": pf.Alignment = ppAlignJustify
        End Select
        ' Note: ParagraphFormat has no LeftMargin in PowerPoint VBA
        ' Indent is controlled via IndentLevel on bullet styles only
    Next i
    On Error GoTo 0

    shp.Tags.Add "PPTXA_STYLE_PAR", styleID
    MCore.PushUndo "style-par", "Apply paragraph style: " & styleID, states
End Sub

' ============================================================
' Table Style — Read / Capture / Apply
' ============================================================
' Format: hdrFill|hdrText|hdrFont|hdrSize|hdrBold|hdrAlign|
'         bodyFill|bodyText|bodyFont|bodySize|bodyBold|bodyAlign|
'         altFill|banded|borderWt|borderClr
' Indices: 0-5 header, 6-11 body, 12 altFill, 13 banded, 14 borderWt, 15 borderClr

Public Function GetTableStyle(ByVal styleID As String) As Variant
    ' Returns Array(16 fields) or Null
    Dim raw As String: raw = ReadProp(PREFIX_TBL & styleID)
    If Len(raw) = 0 Then raw = BuiltinTBL(styleID)
    If Len(raw) = 0 Then GetTableStyle = Null: Exit Function
    Dim parts As Variant: parts = Split(raw, "|")
    If UBound(parts) < 15 Then GetTableStyle = Null: Exit Function
    GetTableStyle = parts
End Function

Public Function CaptureTableStyle(ByVal shp As Shape) As String
    ' Reads formatting from a table shape and returns pipe-delimited TBL string.
    ' Returns "" on failure.
    If Not MCore.IsTable(shp) Then CaptureTableStyle = "": Exit Function

    Dim tbl As Table: Set tbl = shp.Table
    If tbl.Rows.Count < 1 Or tbl.Columns.Count < 1 Then CaptureTableStyle = "": Exit Function

    On Error Resume Next

    ' --- Header (row 1, cell 1) ---
    Dim hdrCell As Shape: Set hdrCell = tbl.Cell(1, 1).Shape
    Dim hdrFill As String:  hdrFill  = ReadCellFill(hdrCell)
    Dim hdrText As String:  hdrText  = ReadCellTextColor(hdrCell)
    Dim hdrFont As String:  hdrFont  = ReadCellFont(hdrCell)
    Dim hdrSize As String:  hdrSize  = ReadCellFontSize(hdrCell)
    Dim hdrBold As String:  hdrBold  = ReadCellBold(hdrCell)
    Dim hdrAlign As String: hdrAlign = ReadCellAlign(hdrCell)

    ' --- Body (row 2, cell 1 — or row 1 if only 1 row) ---
    Dim bodyRow As Long: bodyRow = IIf(tbl.Rows.Count >= 2, 2, 1)
    Dim bodyCell As Shape: Set bodyCell = tbl.Cell(bodyRow, 1).Shape
    Dim bodyFill As String:  bodyFill  = ReadCellFill(bodyCell)
    Dim bodyText As String:  bodyText  = ReadCellTextColor(bodyCell)
    Dim bodyFont As String:  bodyFont  = ReadCellFont(bodyCell)
    Dim bodySize As String:  bodySize  = ReadCellFontSize(bodyCell)
    Dim bodyBold As String:  bodyBold  = ReadCellBold(bodyCell)
    Dim bodyAlign As String: bodyAlign = ReadCellAlign(bodyCell)

    ' --- Alternate row (row 3 if it exists and differs from row 2) ---
    Dim altFill As String: altFill = "none"
    Dim banded As String:  banded  = "0"
    If tbl.Rows.Count >= 3 Then
        Dim altCell As Shape: Set altCell = tbl.Cell(3, 1).Shape
        Dim row3Fill As String: row3Fill = ReadCellFill(altCell)
        If row3Fill <> bodyFill And row3Fill <> "none" Then
            altFill = row3Fill
            banded = "1"
        End If
    End If

    ' --- Borders (read from cell 1,1 bottom border) ---
    Dim borderWt As String:  borderWt  = "0.5"
    Dim borderClr As String: borderClr = "#D5D8DC"
    Dim brd As Object
    Set brd = tbl.Cell(1, 1).Borders(ppBorderBottom)
    If Err.Number = 0 Then
        If brd.Visible = msoTrue Then
            borderWt = CStr(brd.Weight)
            borderClr = MCore.LongToHex(brd.ForeColor.RGB)
        Else
            borderWt = "0"
            borderClr = "none"
        End If
    End If
    Err.Clear
    On Error GoTo 0

    CaptureTableStyle = hdrFill & "|" & hdrText & "|" & hdrFont & "|" & hdrSize & "|" & hdrBold & "|" & hdrAlign & "|" & _
        bodyFill & "|" & bodyText & "|" & bodyFont & "|" & bodySize & "|" & bodyBold & "|" & bodyAlign & "|" & _
        altFill & "|" & banded & "|" & borderWt & "|" & borderClr
End Function

' --- Cell reading helpers ---

Private Function ReadCellFill(ByVal cellShp As Shape) As String
    On Error Resume Next
    If cellShp.Fill.Type = msoFillSolid Then
        ReadCellFill = MCore.LongToHex(cellShp.Fill.ForeColor.RGB)
    Else
        ReadCellFill = "#FFFFFF"
    End If
    If Err.Number <> 0 Then ReadCellFill = "#FFFFFF": Err.Clear
    On Error GoTo 0
End Function

Private Function ReadCellTextColor(ByVal cellShp As Shape) As String
    On Error Resume Next
    ReadCellTextColor = "#000000"
    If cellShp.HasTextFrame Then
        If cellShp.TextFrame.HasText Then
            ReadCellTextColor = MCore.LongToHex(cellShp.TextFrame.TextRange.Font.Color.RGB)
        Else
            ReadCellTextColor = MCore.LongToHex(cellShp.TextFrame.TextRange.Font.Color.RGB)
        End If
    End If
    If Err.Number <> 0 Then ReadCellTextColor = "#000000": Err.Clear
    On Error GoTo 0
End Function

Private Function ReadCellFont(ByVal cellShp As Shape) As String
    On Error Resume Next
    ReadCellFont = "Calibri"
    If cellShp.HasTextFrame Then
        ReadCellFont = cellShp.TextFrame.TextRange.Font.Name
    End If
    If Err.Number <> 0 Or Len(ReadCellFont) = 0 Then ReadCellFont = "Calibri": Err.Clear
    On Error GoTo 0
End Function

Private Function ReadCellFontSize(ByVal cellShp As Shape) As String
    On Error Resume Next
    ReadCellFontSize = "10"
    If cellShp.HasTextFrame Then
        ReadCellFontSize = CStr(cellShp.TextFrame.TextRange.Font.Size)
    End If
    If Err.Number <> 0 Then ReadCellFontSize = "10": Err.Clear
    On Error GoTo 0
End Function

Private Function ReadCellBold(ByVal cellShp As Shape) As String
    On Error Resume Next
    ReadCellBold = "0"
    If cellShp.HasTextFrame Then
        If cellShp.TextFrame.TextRange.Font.Bold = msoTrue Then ReadCellBold = "1"
    End If
    If Err.Number <> 0 Then ReadCellBold = "0": Err.Clear
    On Error GoTo 0
End Function

Private Function ReadCellAlign(ByVal cellShp As Shape) As String
    On Error Resume Next
    ReadCellAlign = "left"
    If cellShp.HasTextFrame Then
        Select Case cellShp.TextFrame.TextRange.ParagraphFormat.Alignment
            Case ppAlignLeft:    ReadCellAlign = "left"
            Case ppAlignCenter:  ReadCellAlign = "center"
            Case ppAlignRight:   ReadCellAlign = "right"
            Case ppAlignJustify: ReadCellAlign = "justify"
        End Select
    End If
    If Err.Number <> 0 Then ReadCellAlign = "left": Err.Clear
    On Error GoTo 0
End Function

' ============================================================
' Apply Table Style
' ============================================================

Public Sub ApplyTableStyle(ByVal shp As Shape, ByVal styleID As String)
    Dim style As Variant: style = GetTableStyle(styleID)
    If IsNull(style) Then MsgBox "Table style '" & styleID & "' not found.", vbExclamation: Exit Sub
    If Not MCore.IsTable(shp) Then MsgBox "Selected shape is not a table.", vbInformation: Exit Sub

    Dim tbl As Table: Set tbl = shp.Table

    ' Parse style fields
    Dim hdrFillRGB As Long, hdrTextRGB As Long, hdrFont As String, hdrSize As Single, hdrBold As Boolean
    Dim bodyFillRGB As Long, bodyTextRGB As Long, bodyFont As String, bodySize As Single, bodyBold As Boolean
    Dim altFillRGB As Long, isBanded As Boolean, borderWt As Single, borderClrRGB As Long
    Dim hdrAlign As Long, bodyAlign As Long
    Dim r As Long, g As Long, b As Long

    MCore.HexToRGB CStr(style(0)), r, g, b: hdrFillRGB = RGB(r, g, b)
    MCore.HexToRGB CStr(style(1)), r, g, b: hdrTextRGB = RGB(r, g, b)
    hdrFont = CStr(style(2)): hdrSize = CSng(style(3))
    hdrBold = (CStr(style(4)) = "1")
    hdrAlign = AlignToPP(CStr(style(5)))

    MCore.HexToRGB CStr(style(6)), r, g, b: bodyFillRGB = RGB(r, g, b)
    MCore.HexToRGB CStr(style(7)), r, g, b: bodyTextRGB = RGB(r, g, b)
    bodyFont = CStr(style(8)): bodySize = CSng(style(9))
    bodyBold = (CStr(style(10)) = "1")
    bodyAlign = AlignToPP(CStr(style(11)))

    Dim altFillStr As String: altFillStr = CStr(style(12))
    isBanded = (CStr(style(13)) = "1")
    If isBanded And LCase(altFillStr) <> "none" Then
        MCore.HexToRGB altFillStr, r, g, b: altFillRGB = RGB(r, g, b)
    End If

    borderWt = CSng(style(14))
    Dim borderClrStr As String: borderClrStr = CStr(style(15))
    Dim hasBorder As Boolean: hasBorder = (LCase(borderClrStr) <> "none" And borderWt > 0)
    If hasBorder Then
        MCore.HexToRGB borderClrStr, r, g, b: borderClrRGB = RGB(r, g, b)
    End If

    ' Apply to every cell
    Dim ri As Long, ci As Long
    On Error Resume Next
    For ri = 1 To tbl.Rows.Count
        For ci = 1 To tbl.Columns.Count
            Dim cellShp As Shape: Set cellShp = tbl.Cell(ri, ci).Shape
            If Err.Number <> 0 Then Err.Clear: GoTo TBLNextCell

            If ri = 1 Then
                ' Header row
                cellShp.Fill.Solid
                cellShp.Fill.ForeColor.RGB = hdrFillRGB
                If cellShp.HasTextFrame Then
                    cellShp.TextFrame.TextRange.Font.Name = hdrFont
                    cellShp.TextFrame.TextRange.Font.Size = hdrSize
                    cellShp.TextFrame.TextRange.Font.Bold = IIf(hdrBold, msoTrue, msoFalse)
                    cellShp.TextFrame.TextRange.Font.Color.RGB = hdrTextRGB
                    cellShp.TextFrame.TextRange.ParagraphFormat.Alignment = hdrAlign
                End If
            Else
                ' Body row (with optional banding)
                cellShp.Fill.Solid
                If isBanded And (ri Mod 2 = 1) And LCase(altFillStr) <> "none" Then
                    cellShp.Fill.ForeColor.RGB = altFillRGB
                Else
                    cellShp.Fill.ForeColor.RGB = bodyFillRGB
                End If
                If cellShp.HasTextFrame Then
                    cellShp.TextFrame.TextRange.Font.Name = bodyFont
                    cellShp.TextFrame.TextRange.Font.Size = bodySize
                    cellShp.TextFrame.TextRange.Font.Bold = IIf(bodyBold, msoTrue, msoFalse)
                    cellShp.TextFrame.TextRange.Font.Color.RGB = bodyTextRGB
                    cellShp.TextFrame.TextRange.ParagraphFormat.Alignment = bodyAlign
                End If
            End If

            ' Borders
            If hasBorder Then
                Dim edge As Long
                For edge = 1 To 4   ' ppBorderTop=1, ppBorderLeft=2, ppBorderBottom=3, ppBorderRight=4
                    tbl.Cell(ri, ci).Borders(edge).Visible = msoTrue
                    tbl.Cell(ri, ci).Borders(edge).ForeColor.RGB = borderClrRGB
                    tbl.Cell(ri, ci).Borders(edge).Weight = borderWt
                    Err.Clear
                Next edge
            Else
                For edge = 1 To 4
                    tbl.Cell(ri, ci).Borders(edge).Visible = msoFalse
                    Err.Clear
                Next edge
            End If

            Err.Clear
TBLNextCell:
        Next ci
    Next ri
    On Error GoTo 0

    shp.Tags.Add "PPTXA_STYLE_TBL", styleID
End Sub

Private Function AlignToPP(ByVal alignStr As String) As Long
    Select Case LCase(alignStr)
        Case "center":  AlignToPP = ppAlignCenter
        Case "right":   AlignToPP = ppAlignRight
        Case "justify": AlignToPP = ppAlignJustify
        Case Else:      AlignToPP = ppAlignLeft
    End Select
End Function

' ============================================================
' Style CRUD
' ============================================================

Public Function ListStyles(ByVal category As String) As Collection
    ' category: "TXT", "SHP", "PAR", "TBL"
    ' Returns Collection of Array(id, rawValue)
    Dim result As New Collection
    Dim prefix As String
    Select Case UCase(category)
        Case "TXT": prefix = PREFIX_TXT
        Case "SHP": prefix = PREFIX_SHP
        Case "PAR": prefix = PREFIX_PAR
        Case "TBL": prefix = PREFIX_TBL
        Case Else: Set ListStyles = result: Exit Function
    End Select

    On Error Resume Next
    Dim prop As DocumentProperty
    For Each prop In ActivePresentation.CustomDocumentProperties
        If Left(prop.Name, Len(prefix)) = prefix Then
            Dim sid As String: sid = Mid(prop.Name, Len(prefix) + 1)
            result.Add Array(sid, prop.Value)
        End If
    Next prop
    Err.Clear
    On Error GoTo 0

    Set ListStyles = result
End Function

Public Sub SaveStyle(ByVal category As String, ByVal styleID As String, ByVal value As String)
    Dim prefix As String
    Select Case UCase(category)
        Case "TXT": prefix = PREFIX_TXT
        Case "SHP": prefix = PREFIX_SHP
        Case "PAR": prefix = PREFIX_PAR
        Case "TBL": prefix = PREFIX_TBL
        Case Else: Exit Sub
    End Select

    Dim propName As String: propName = prefix & styleID

    On Error Resume Next
    ActivePresentation.CustomDocumentProperties(propName).Value = value
    If Err.Number <> 0 Then
        Err.Clear
        ActivePresentation.CustomDocumentProperties.Add propName, False, msoPropertyTypeString, value
    End If
    On Error GoTo 0
End Sub

Public Function GetStyleCount() As Long
    ' Returns total number of PPTXA styles in CustomDocumentProperties
    Dim cnt As Long: cnt = 0
    On Error Resume Next
    Dim prop As DocumentProperty
    For Each prop In ActivePresentation.CustomDocumentProperties
        If Left(prop.Name, 6) = "PPTXA_" Then cnt = cnt + 1
    Next prop
    Err.Clear
    On Error GoTo 0
    GetStyleCount = cnt
End Function

Public Sub DeleteStyle(ByVal category As String, ByVal styleID As String)
    Dim prefix As String
    Select Case UCase(category)
        Case "TXT": prefix = PREFIX_TXT
        Case "SHP": prefix = PREFIX_SHP
        Case "PAR": prefix = PREFIX_PAR
        Case "TBL": prefix = PREFIX_TBL
        Case Else: Exit Sub
    End Select

    On Error Resume Next
    ActivePresentation.CustomDocumentProperties(prefix & styleID).Delete
    Err.Clear
    On Error GoTo 0
End Sub

' ============================================================
' Style Audit
' ============================================================

Public Function AuditStyles() As Collection
    ' Returns Collection of Array(slideNum, shapeName, category, styleID, property, expected, actual)
    Dim result As New Collection
    Dim sld As Slide
    Dim shp As Shape

    For Each sld In ActivePresentation.Slides
        For Each shp In sld.Shapes
            AuditShapeStyle shp, sld.SlideIndex, result
        Next shp
    Next sld

    Set AuditStyles = result
End Function

Private Sub AuditShapeStyle(ByVal shp As Shape, ByVal slideNum As Long, ByRef result As Collection)
    On Error Resume Next

    ' Check text style tag
    Dim txtTag As String: txtTag = shp.Tags("PPTXA_STYLE_TXT")
    If Len(txtTag) > 0 Then
        Dim ts As Variant: ts = GetTextStyle(txtTag)
        If Not IsNull(ts) And shp.HasTextFrame Then
            Dim tr As TextRange: Set tr = shp.TextFrame.TextRange
            If CStr(tr.Font.Name) <> CStr(ts(0)) Then
                result.Add Array(slideNum, shp.Name, "TXT", txtTag, "Font", CStr(ts(0)), CStr(tr.Font.Name))
            End If
            If Abs(tr.Font.Size - CSng(ts(1))) > 0.5 Then
                result.Add Array(slideNum, shp.Name, "TXT", txtTag, "Size", CStr(ts(1)), CStr(tr.Font.Size))
            End If
        End If
    End If

    ' Check shape style tag
    Dim shpTag As String: shpTag = shp.Tags("PPTXA_STYLE_SHP")
    If Len(shpTag) > 0 Then
        Dim ss As Variant: ss = GetShapeStyle(shpTag)
        If Not IsNull(ss) Then
            Dim r As Long, g As Long, b As Long
            MCore.HexToRGB CStr(ss(0)), r, g, b
            Dim expectedRGB As Long: expectedRGB = RGB(r, g, b)
            If shp.Fill.Type = msoFillSolid Then
                If shp.Fill.ForeColor.RGB <> expectedRGB Then
                    result.Add Array(slideNum, shp.Name, "SHP", shpTag, "Fill", CStr(ss(0)), _
                        MCore.RGBToHex(shp.Fill.ForeColor.RGB And &HFF, _
                        (shp.Fill.ForeColor.RGB \ &H100) And &HFF, _
                        (shp.Fill.ForeColor.RGB \ &H10000) And &HFF))
                End If
            End If
        End If
    End If

    Err.Clear
    On Error GoTo 0
End Sub
