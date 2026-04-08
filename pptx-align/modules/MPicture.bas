Attribute VB_Name = "MPicture"
Option Explicit

' ============================================================
' MPicture.bas — Picture Utilities
' ============================================================
' Reset crop/size, restore aspect ratio, fit to frame, compress report.

' ============================================================
' Reset Picture to 100% (remove crop + restore original size)
' ============================================================

Public Sub ResetPicture()
    On Error GoTo Err1
    Dim shp As Shape: Set shp = MCore.GetSelectedShape()
    If shp Is Nothing Then MsgBox "Select a picture first.", vbInformation: Exit Sub
    If Not IsPicture(shp) Then MsgBox "Selected shape is not a picture.", vbInformation: Exit Sub

    Dim states As New Collection
    states.Add MCore.CaptureShapeState(shp)

    On Error Resume Next
    ' Remove all crops
    shp.PictureFormat.CropLeft   = 0
    shp.PictureFormat.CropRight  = 0
    shp.PictureFormat.CropTop    = 0
    shp.PictureFormat.CropBottom = 0
    ' Restore original 100% size
    shp.ScaleWidth  1, msoTrue, msoScaleFromTopLeft
    shp.ScaleHeight 1, msoTrue, msoScaleFromTopLeft
    If Err.Number <> 0 Then
        Err.Clear
        MsgBox "Could not restore original size. The picture may be linked or embedded in a group.", _
            vbInformation, "Reset Picture"
        Exit Sub
    End If
    On Error GoTo Err1

    MCore.PushUndo "picture", "Reset picture to 100%", states
    Exit Sub
Err1:
    MsgBox "Reset picture error: " & Err.Description, vbExclamation
End Sub

' ============================================================
' Reset Aspect Ratio (restore original ratio, keep current width)
' ============================================================

Public Sub ResetAspectRatio()
    On Error GoTo Err1
    Dim shp As Shape: Set shp = MCore.GetSelectedShape()
    If shp Is Nothing Then MsgBox "Select a picture first.", vbInformation: Exit Sub
    If Not IsPicture(shp) Then MsgBox "Selected shape is not a picture.", vbInformation: Exit Sub

    Dim states As New Collection
    states.Add MCore.CaptureShapeState(shp)

    Dim curW As Single: curW = shp.Width
    Dim curL As Single: curL = shp.Left
    Dim curT As Single: curT = shp.Top

    On Error Resume Next
    ' Scale to 100% to get original dimensions
    shp.ScaleWidth  1, msoTrue, msoScaleFromTopLeft
    shp.ScaleHeight 1, msoTrue, msoScaleFromTopLeft
    Dim origW As Single: origW = shp.Width
    Dim origH As Single: origH = shp.Height

    If Err.Number <> 0 Or origW <= 0 Then
        Err.Clear
        ' Restore and bail
        shp.Left = curL: shp.Top = curT: shp.Width = curW
        MsgBox "Could not determine original dimensions.", vbInformation, "Reset Aspect Ratio"
        Exit Sub
    End If

    ' Apply current width with corrected height
    shp.Width  = curW
    shp.Height = curW * (origH / origW)
    shp.Left   = curL
    shp.Top    = curT
    On Error GoTo Err1

    MCore.PushUndo "picture", "Reset aspect ratio", states
    Exit Sub
Err1:
    MsgBox "Reset aspect ratio error: " & Err.Description, vbExclamation
End Sub

' ============================================================
' Fit to Shape (fill frame without distortion, centre-crop overflow)
' ============================================================

Public Sub FitToShape()
    On Error GoTo Err1
    Dim shp As Shape: Set shp = MCore.GetSelectedShape()
    If shp Is Nothing Then MsgBox "Select a picture first.", vbInformation: Exit Sub
    If Not IsPicture(shp) Then MsgBox "Selected shape is not a picture.", vbInformation: Exit Sub

    Dim states As New Collection
    states.Add MCore.CaptureShapeState(shp)

    Dim frameW As Single: frameW = shp.Width
    Dim frameH As Single: frameH = shp.Height
    Dim frameL As Single: frameL = shp.Left
    Dim frameT As Single: frameT = shp.Top

    On Error Resume Next
    ' Remove crop to get true original size
    shp.PictureFormat.CropLeft   = 0
    shp.PictureFormat.CropRight  = 0
    shp.PictureFormat.CropTop    = 0
    shp.PictureFormat.CropBottom = 0
    shp.ScaleWidth  1, msoTrue, msoScaleFromTopLeft
    shp.ScaleHeight 1, msoTrue, msoScaleFromTopLeft
    Dim origW As Single: origW = shp.Width
    Dim origH As Single: origH = shp.Height

    If Err.Number <> 0 Or origW <= 0 Or origH <= 0 Then
        Err.Clear
        MsgBox "Could not determine original dimensions.", vbInformation, "Fit to Shape"
        Exit Sub
    End If

    ' Scale factor: cover (fill) mode — use the larger ratio
    Dim scaleW As Single: scaleW = frameW / origW
    Dim scaleH As Single: scaleH = frameH / origH
    Dim sf As Single: If scaleW > scaleH Then sf = scaleW Else sf = scaleH

    Dim scaledW As Single: scaledW = origW * sf
    Dim scaledH As Single: scaledH = origH * sf

    ' Scale picture to fill frame
    shp.ScaleWidth  sf, msoTrue, msoScaleFromTopLeft
    shp.ScaleHeight sf, msoTrue, msoScaleFromTopLeft

    ' Centre-crop overflow
    Dim cropX As Single: cropX = (scaledW - frameW) / 2
    Dim cropY As Single: cropY = (scaledH - frameH) / 2
    If cropX > 0 Then
        shp.PictureFormat.CropLeft  = cropX
        shp.PictureFormat.CropRight = cropX
    End If
    If cropY > 0 Then
        shp.PictureFormat.CropTop    = cropY
        shp.PictureFormat.CropBottom = cropY
    End If

    ' Lock frame to original size/position
    shp.Width  = frameW
    shp.Height = frameH
    shp.Left   = frameL
    shp.Top    = frameT
    On Error GoTo Err1

    MCore.PushUndo "picture", "Fit picture to shape", states
    Exit Sub
Err1:
    MsgBox "Fit to shape error: " & Err.Description, vbExclamation
End Sub

' ============================================================
' Compress All Pictures — report + guidance
' ============================================================

Public Sub CompressPictures()
    On Error GoTo Err1
    Dim total As Long: total = 0
    Dim sld As Slide
    Dim shp As Shape

    For Each sld In ActivePresentation.Slides
        For Each shp In sld.Shapes
            On Error Resume Next
            If shp.Type = msoPicture Or shp.Type = msoLinkedPicture Then
                total = total + 1
            ElseIf shp.Type = msoPlaceholder Then
                If shp.PlaceholderFormat.ContainedType = msoPicture Then
                    total = total + 1
                End If
            End If
            Err.Clear
            On Error GoTo Err1
        Next shp
    Next sld

    Dim msg As String
    msg = "PICTURE SUMMARY" & vbCrLf
    msg = msg & "Total pictures: " & total & vbCrLf & vbCrLf
    msg = msg & "To compress all pictures in PowerPoint:" & vbCrLf
    msg = msg & "  1. Click any picture" & vbCrLf
    msg = msg & "  2. Picture Format tab > Compress Pictures" & vbCrLf
    msg = msg & "  3. Uncheck 'Apply only to this picture'" & vbCrLf
    msg = msg & "  4. Choose resolution:" & vbCrLf
    msg = msg & "     - Web (150 ppi) for screen/email" & vbCrLf
    msg = msg & "     - Print (220 ppi) for high quality" & vbCrLf
    msg = msg & "     - E-mail (96 ppi) for smallest file" & vbCrLf
    msg = msg & "  5. Click OK" & vbCrLf & vbCrLf
    msg = msg & "File size reduction tip:" & vbCrLf
    msg = msg & "  File > Save As > Tools > Compress Pictures"

    On Error Resume Next
    UFResults.Show vbModeless
    UFResults.SetResults msg, total & " picture(s)"
    If Err.Number <> 0 Then
        Err.Clear
        MsgBox msg, vbInformation, "Picture Summary"
    End If
    On Error GoTo Err1
    Exit Sub
Err1:
    MsgBox "Compress pictures error: " & Err.Description, vbExclamation
End Sub

' ============================================================
' Helper
' ============================================================

Public Function IsPicture(ByVal shp As Shape) As Boolean
    On Error Resume Next
    If shp.Type = msoPicture Then IsPicture = True: Exit Function
    If shp.Type = msoLinkedPicture Then IsPicture = True: Exit Function
    If shp.Type = msoPlaceholder Then
        If shp.PlaceholderFormat.ContainedType = msoPicture Then
            IsPicture = True: Exit Function
        End If
    End If
    Err.Clear
    On Error GoTo 0
    IsPicture = False
End Function
