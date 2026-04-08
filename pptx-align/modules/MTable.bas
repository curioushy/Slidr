Attribute VB_Name = "MTable"
Option Explicit

' ============================================================
' MTable.bas  —  Table Utilities
' ============================================================

' ============================================================
' Row / Column equalisation
' ============================================================

Public Sub EqualizeRows()
    On Error GoTo Err1
    Dim shp As Shape: Set shp = GetTableShape()
    If shp Is Nothing Then Exit Sub

    Dim tbl As Table: Set tbl = shp.Table
    If tbl.Rows.Count < 2 Then MsgBox "Table has only one row.", vbInformation: Exit Sub

    Dim states As New Collection
    states.Add MCore.CaptureShapeState(shp)

    Dim totalH As Single: totalH = 0
    Dim r As Long
    For r = 1 To tbl.Rows.Count: totalH = totalH + tbl.Rows(r).Height: Next r
    Dim rowH As Single: rowH = totalH / tbl.Rows.Count

    On Error Resume Next
    For r = 1 To tbl.Rows.Count: tbl.Rows(r).Height = rowH: Next r
    On Error GoTo 0

    MCore.PushUndo "table", "Equalize row heights", states
    Exit Sub
Err1:
    MsgBox "Equalize rows error: " & Err.Description, vbExclamation
End Sub

Public Sub EqualizeColumns()
    On Error GoTo Err1
    Dim shp As Shape: Set shp = GetTableShape()
    If shp Is Nothing Then Exit Sub

    Dim tbl As Table: Set tbl = shp.Table
    If tbl.Columns.Count < 2 Then MsgBox "Table has only one column.", vbInformation: Exit Sub

    Dim states As New Collection
    states.Add MCore.CaptureShapeState(shp)

    Dim totalW As Single: totalW = 0
    Dim c As Long
    For c = 1 To tbl.Columns.Count: totalW = totalW + tbl.Columns(c).Width: Next c
    Dim colW As Single: colW = totalW / tbl.Columns.Count

    On Error Resume Next
    For c = 1 To tbl.Columns.Count: tbl.Columns(c).Width = colW: Next c
    On Error GoTo 0

    MCore.PushUndo "table", "Equalize column widths", states
    Exit Sub
Err1:
    MsgBox "Equalize columns error: " & Err.Description, vbExclamation
End Sub

' ============================================================
' Border tools
' ============================================================

Public Sub SetBorderWeight(ByVal pts As Single)
    On Error GoTo Err1
    Dim shp As Shape: Set shp = GetTableShape()
    If shp Is Nothing Then Exit Sub

    Dim tbl As Table: Set tbl = shp.Table
    Dim states As New Collection
    states.Add MCore.CaptureShapeState(shp)

    On Error Resume Next
    Dim r As Long, c As Long
    For r = 1 To tbl.Rows.Count
        For c = 1 To tbl.Columns.Count
            Dim tblCell As Cell: Set tblCell = tbl.Cell(r, c)
            tblCell.Borders(ppBorderLeft).Visible   = msoTrue
            tblCell.Borders(ppBorderRight).Visible  = msoTrue
            tblCell.Borders(ppBorderTop).Visible    = msoTrue
            tblCell.Borders(ppBorderBottom).Visible = msoTrue
            tblCell.Borders(ppBorderLeft).Weight    = pts
            tblCell.Borders(ppBorderRight).Weight   = pts
            tblCell.Borders(ppBorderTop).Weight     = pts
            tblCell.Borders(ppBorderBottom).Weight  = pts
        Next c
    Next r
    On Error GoTo 0

    MCore.PushUndo "table", "Set borders " & pts & "pt", states
    Exit Sub
Err1:
    MsgBox "Set border error: " & Err.Description, vbExclamation
End Sub

Public Sub RemoveBorders()
    On Error GoTo Err1
    Dim shp As Shape: Set shp = GetTableShape()
    If shp Is Nothing Then Exit Sub

    Dim tbl As Table: Set tbl = shp.Table
    Dim states As New Collection
    states.Add MCore.CaptureShapeState(shp)

    On Error Resume Next
    Dim r As Long, c As Long
    For r = 1 To tbl.Rows.Count
        For c = 1 To tbl.Columns.Count
            Dim tblCell As Cell: Set tblCell = tbl.Cell(r, c)
            tblCell.Borders(ppBorderLeft).Visible   = msoFalse
            tblCell.Borders(ppBorderRight).Visible  = msoFalse
            tblCell.Borders(ppBorderTop).Visible    = msoFalse
            tblCell.Borders(ppBorderBottom).Visible = msoFalse
        Next c
    Next r
    On Error GoTo 0

    MCore.PushUndo "table", "Remove all borders", states
    Exit Sub
Err1:
    MsgBox "Remove borders error: " & Err.Description, vbExclamation
End Sub

Public Sub OuterBorderOnly(ByVal pts As Single)
    ' Keep outer edge, remove inner borders
    On Error GoTo Err1
    Dim shp As Shape: Set shp = GetTableShape()
    If shp Is Nothing Then Exit Sub

    Dim tbl As Table: Set tbl = shp.Table
    Dim states As New Collection
    states.Add MCore.CaptureShapeState(shp)
    Dim rMax As Long: rMax = tbl.Rows.Count
    Dim cMax As Long: cMax = tbl.Columns.Count

    On Error Resume Next
    Dim r As Long, c As Long
    For r = 1 To rMax
        For c = 1 To cMax
            Dim tblCell As Cell: Set tblCell = tbl.Cell(r, c)
            ' Hide internal borders, show outer
            Dim showL As Boolean: showL = (c = 1)
            Dim showR As Boolean: showR = (c = cMax)
            Dim showT As Boolean: showT = (r = 1)
            Dim showB As Boolean: showB = (r = rMax)
            tblCell.Borders(ppBorderLeft).Visible   = IIf(showL, msoTrue, msoFalse)
            tblCell.Borders(ppBorderRight).Visible  = IIf(showR, msoTrue, msoFalse)
            tblCell.Borders(ppBorderTop).Visible    = IIf(showT, msoTrue, msoFalse)
            tblCell.Borders(ppBorderBottom).Visible = IIf(showB, msoTrue, msoFalse)
            If showL Then tblCell.Borders(ppBorderLeft).Weight   = pts
            If showR Then tblCell.Borders(ppBorderRight).Weight  = pts
            If showT Then tblCell.Borders(ppBorderTop).Weight    = pts
            If showB Then tblCell.Borders(ppBorderBottom).Weight = pts
        Next c
    Next r
    On Error GoTo 0

    MCore.PushUndo "table", "Outer border only", states
    Exit Sub
Err1:
    MsgBox "Outer border error: " & Err.Description, vbExclamation
End Sub

' ============================================================
' Header row styling
' ============================================================

Public Sub StyleHeaderRow(ByVal fillHex As String, ByVal textHex As String)
    ' Apply fill + bold text colour to row 1
    On Error GoTo Err1
    Dim shp As Shape: Set shp = GetTableShape()
    If shp Is Nothing Then Exit Sub

    Dim tbl As Table: Set tbl = shp.Table
    Dim states As New Collection
    states.Add MCore.CaptureShapeState(shp)

    Dim fr As Long, fg As Long, fb As Long
    MCore.HexToRGB fillHex, fr, fg, fb
    Dim fRGB As Long: fRGB = RGB(fr, fg, fb)

    Dim tr As Long, tg As Long, tb2 As Long
    MCore.HexToRGB textHex, tr, tg, tb2
    Dim tRGB As Long: tRGB = RGB(tr, tg, tb2)

    On Error Resume Next
    Dim c As Long
    For c = 1 To tbl.Columns.Count
        Dim tblCell As Cell: Set tblCell = tbl.Cell(1, c)
        tblCell.Shape.Fill.Solid
        tblCell.Shape.Fill.ForeColor.RGB = fRGB
        tblCell.Shape.TextFrame.TextRange.Font.Color.RGB = tRGB
        tblCell.Shape.TextFrame.TextRange.Font.Bold = msoTrue
    Next c
    On Error GoTo 0

    MCore.PushUndo "table", "Style header row", states
    Exit Sub
Err1:
    MsgBox "Header row style error: " & Err.Description, vbExclamation
End Sub

Public Function GetTableInfo() As String
    Dim shp As Shape: Set shp = MCore.GetSelectedShape()
    If shp Is Nothing Then GetTableInfo = "No shape selected": Exit Function
    If Not MCore.IsTable(shp) Then GetTableInfo = "Not a table": Exit Function
    Dim tbl As Table: Set tbl = shp.Table
    GetTableInfo = tbl.Rows.Count & " rows x " & tbl.Columns.Count & " cols"
End Function

' ============================================================
' Explode Table — convert each cell to an individual textbox
' ============================================================
' Preserves: per-run font (name, size, bold, italic, underline,
'   color), paragraph alignment, cell fill, vertical anchor,
'   margins, and word wrap.

Public Sub ExplodeTable()
    On Error GoTo Err1
    Dim shp As Shape: Set shp = GetTableShape()
    If shp Is Nothing Then Exit Sub

    Dim tbl As Table: Set tbl = shp.Table
    Dim rCount As Long: rCount = tbl.Rows.Count
    Dim cCount As Long: cCount = tbl.Columns.Count

    ' Build cumulative column X and row Y positions
    Dim colX() As Single: ReDim colX(1 To cCount)
    Dim rowY() As Single: ReDim rowY(1 To rCount)
    Dim cx As Single: cx = shp.Left
    Dim c As Long
    For c = 1 To cCount: colX(c) = cx: cx = cx + tbl.Columns(c).Width: Next c
    Dim ry As Single: ry = shp.Top
    Dim r As Long
    For r = 1 To rCount: rowY(r) = ry: ry = ry + tbl.Rows(r).Height: Next r

    Dim sld As Slide: Set sld = ActiveWindow.View.Slide
    Dim created As Long: created = 0

    For r = 1 To rCount
        For c = 1 To cCount
            On Error Resume Next
            Dim tblCell As Cell: Set tblCell = tbl.Cell(r, c)
            If Err.Number <> 0 Then Err.Clear: GoTo ExplodeSkip

            Dim srcTF As TextFrame: Set srcTF = tblCell.Shape.TextFrame
            Dim srcRange As TextRange: Set srcRange = srcTF.TextRange
            Dim cellText As String: cellText = srcRange.Text
            Dim cellW As Single: cellW = tbl.Columns(c).Width
            Dim cellH As Single: cellH = tbl.Rows(r).Height

            ' Create textbox at cell position
            Dim tb As Shape
            Set tb = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, _
                colX(c), rowY(r), cellW, cellH)
            If Err.Number <> 0 Then Err.Clear: GoTo ExplodeSkip

            ' Word wrap + margins
            tb.TextFrame.WordWrap = msoTrue
            tb.TextFrame.MarginLeft = srcTF.MarginLeft
            tb.TextFrame.MarginRight = srcTF.MarginRight
            tb.TextFrame.MarginTop = srcTF.MarginTop
            tb.TextFrame.MarginBottom = srcTF.MarginBottom
            tb.TextFrame.VerticalAnchor = srcTF.VerticalAnchor
            Err.Clear

            ' Cell fill -> textbox fill
            If tblCell.Shape.Fill.Type = msoFillSolid Then
                tb.Fill.Solid
                tb.Fill.ForeColor.RGB = tblCell.Shape.Fill.ForeColor.RGB
            End If
            Err.Clear

            ' Set text
            tb.TextFrame.TextRange.Text = cellText

            ' Copy run-by-run formatting
            If Len(cellText) > 0 Then
                Dim pos As Long: pos = 1
                Dim k As Long
                For k = 1 To srcRange.Runs.Count
                    Dim srcRun As TextRange: Set srcRun = srcRange.Runs(k)
                    Dim runLen As Long: runLen = Len(srcRun.Text)
                    If runLen > 0 And pos + runLen - 1 <= Len(cellText) Then
                        Dim destRun As TextRange
                        Set destRun = tb.TextFrame.TextRange.Characters(pos, runLen)
                        destRun.Font.Name = srcRun.Font.Name
                        destRun.Font.Size = srcRun.Font.Size
                        destRun.Font.Bold = srcRun.Font.Bold
                        destRun.Font.Italic = srcRun.Font.Italic
                        destRun.Font.Underline = srcRun.Font.Underline
                        destRun.Font.Color.RGB = srcRun.Font.Color.RGB
                        pos = pos + runLen
                    End If
                    Err.Clear
                Next k

                ' Paragraph alignment
                tb.TextFrame.TextRange.ParagraphFormat.Alignment = _
                    srcRange.ParagraphFormat.Alignment
                Err.Clear
            End If

            created = created + 1
ExplodeSkip:
            Err.Clear
            On Error GoTo Err1
        Next c
    Next r

    ' Offer to delete original table
    If created > 0 Then
        If MsgBox("Delete the original table?", vbYesNo + vbQuestion, "Explode Table") = vbYes Then
            On Error Resume Next: shp.Delete: Err.Clear
            On Error GoTo Err1
        End If
    End If

    MsgBox "Exploded to " & created & " textbox(es).", vbInformation, "Explode Table"
    Exit Sub
Err1: MsgBox "Explode table error: " & Err.Description, vbExclamation
End Sub

' ============================================================
' Implode to Table — convert grid of shapes to a table
' ============================================================
' Preserves: per-run font, paragraph alignment, shape fill -> cell fill.
' Sorts selected shapes in reading order (top then left), asks for
' the number of columns, builds the table inside the bounding box.

Public Sub ImplodeToTable()
    On Error GoTo Err1
    Dim allShapes As Collection: Set allShapes = MCore.GetSelectedShapes()
    If allShapes.Count < 2 Then
        MsgBox "Select 2 or more shapes to convert to a table.", vbInformation
        Exit Sub
    End If

    ' Ask for column count
    Dim colsStr As String
    colsStr = InputBox("Enter number of table columns:", "Implode to Table", "2")
    If Len(colsStr) = 0 Then Exit Sub
    Dim cCount As Long
    On Error Resume Next
    cCount = CLng(colsStr)
    If Err.Number <> 0 Or cCount < 1 Or cCount > allShapes.Count Then
        Err.Clear
        MsgBox "Invalid column count.", vbInformation: Exit Sub
    End If
    On Error GoTo Err1

    Dim rCount As Long: rCount = -Int(-CDbl(allShapes.Count) / CDbl(cCount))  ' ceiling div

    ' Sort by reading order (top then left)
    Dim arr() As Shape: ReDim arr(1 To allShapes.Count)
    Dim i As Long
    For i = 1 To allShapes.Count: Set arr(i) = allShapes(i): Next i
    Dim j As Long, tmp As Shape, swapIt As Boolean
    For i = 1 To UBound(arr) - 1
        For j = i + 1 To UBound(arr)
            swapIt = False
            If arr(j).Top < arr(i).Top - 5 Then
                swapIt = True
            ElseIf Abs(arr(j).Top - arr(i).Top) <= 5 Then
                If arr(j).Left < arr(i).Left Then swapIt = True
            End If
            If swapIt Then Set tmp = arr(i): Set arr(i) = arr(j): Set arr(j) = tmp
        Next j
    Next i

    ' Compute bounding box
    Dim bL As Single: bL = arr(1).Left
    Dim bT As Single: bT = arr(1).Top
    Dim bR As Single: bR = arr(1).Left + arr(1).Width
    Dim bB As Single: bB = arr(1).Top + arr(1).Height
    For i = 2 To UBound(arr)
        If arr(i).Left < bL Then bL = arr(i).Left
        If arr(i).Top  < bT Then bT = arr(i).Top
        If arr(i).Left + arr(i).Width  > bR Then bR = arr(i).Left + arr(i).Width
        If arr(i).Top  + arr(i).Height > bB Then bB = arr(i).Top  + arr(i).Height
    Next i

    ' Create table
    Dim sld As Slide: Set sld = ActiveWindow.View.Slide
    Dim tblShp As Shape
    Set tblShp = sld.Shapes.AddTable(rCount, cCount, bL, bT, bR - bL, bB - bT)
    Dim tbl As Table: Set tbl = tblShp.Table

    ' Populate cells in reading order
    Dim idx As Long: idx = 1
    Dim r As Long, c As Long
    For r = 1 To rCount
        For c = 1 To cCount
            If idx > UBound(arr) Then GoTo ImplodeDone

            On Error Resume Next
            Dim srcShp As Shape: Set srcShp = arr(idx)

            If srcShp.HasTextFrame Then
                Dim srcRange As TextRange
                Set srcRange = srcShp.TextFrame.TextRange
                Dim srcText As String: srcText = srcRange.Text

                Dim destCell As Cell: Set destCell = tbl.Cell(r, c)
                Dim destRange As TextRange
                Set destRange = destCell.Shape.TextFrame.TextRange

                ' Set text
                destRange.Text = srcText

                ' Copy run-by-run formatting
                If Len(srcText) > 0 Then
                    Dim pos As Long: pos = 1
                    Dim k As Long
                    For k = 1 To srcRange.Runs.Count
                        Dim srcRun As TextRange: Set srcRun = srcRange.Runs(k)
                        Dim runLen As Long: runLen = Len(srcRun.Text)
                        If runLen > 0 And pos + runLen - 1 <= Len(srcText) Then
                            Dim destRun As TextRange
                            Set destRun = destRange.Characters(pos, runLen)
                            destRun.Font.Name = srcRun.Font.Name
                            destRun.Font.Size = srcRun.Font.Size
                            destRun.Font.Bold = srcRun.Font.Bold
                            destRun.Font.Italic = srcRun.Font.Italic
                            destRun.Font.Underline = srcRun.Font.Underline
                            destRun.Font.Color.RGB = srcRun.Font.Color.RGB
                            pos = pos + runLen
                        End If
                        Err.Clear
                    Next k

                    ' Paragraph alignment
                    destRange.ParagraphFormat.Alignment = _
                        srcRange.ParagraphFormat.Alignment
                    Err.Clear
                End If

                ' Source shape fill -> table cell fill
                If srcShp.Fill.Type = msoFillSolid Then
                    destCell.Shape.Fill.Solid
                    destCell.Shape.Fill.ForeColor.RGB = srcShp.Fill.ForeColor.RGB
                End If
                Err.Clear
            End If

            Err.Clear
            On Error GoTo Err1
            idx = idx + 1
        Next c
    Next r

ImplodeDone:
    On Error GoTo Err1

    ' Offer to delete originals
    If MsgBox("Delete original " & UBound(arr) & " shape(s)?", vbYesNo + vbQuestion, "Implode to Table") = vbYes Then
        For i = UBound(arr) To 1 Step -1
            On Error Resume Next: arr(i).Delete: Err.Clear
        Next i
        On Error GoTo Err1
    End If

    Exit Sub
Err1: MsgBox "Implode to table error: " & Err.Description, vbExclamation
End Sub

' ============================================================
' Helper
' ============================================================

Private Function GetTableShape() As Shape
    Dim shp As Shape: Set shp = MCore.GetSelectedShape()
    If shp Is Nothing Then
        MsgBox "Select a table first.", vbInformation: Exit Function
    End If
    If Not MCore.IsTable(shp) Then
        MsgBox "Selected shape is not a table.", vbInformation: Exit Function
    End If
    Set GetTableShape = shp
End Function
